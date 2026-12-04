using ExtractStatementPDF.AR;
using ExtractStatementPDF.RxOffice;
using System.Reactive.Linq;
using System.Reactive.Subjects;
using System.Text.RegularExpressions;

namespace ExtractStatementPDF.Consolidation
{
    public record FileMatchResult(
        string Name,
        IEnumerable<FileInfo> CsvFiles,
        IEnumerable<FileInfo> ArFiles
    );

    public record ProgressUpdate(string Message);

    public class BatchProcesingEngine
    {
        private ARExtractor _arExtractor = new ARExtractor();

        private RxOfficeExtractor _rxOfficeExtractor = new RxOfficeExtractor();

        private ConsolidatedStatementExcel _excelGenerator = new ConsolidatedStatementExcel();

        public BatchProcesingEngine() { }

        public void Verify(string directory)
        {
            var directoryInfo = new DirectoryInfo(directory);
            var arCopies = new List<FileInfo>();
            var csvs = new List<FileInfo>();

            foreach (var file in directoryInfo.GetFiles($"{Subdirectories.Verification}/*", SearchOption.AllDirectories))
            {
                switch (file.Extension.ToLowerInvariant())
                {
                    case ".pdf":
                    case ".xls":
                    case ".ods":
                        arCopies.Add(file);
                        break;
                }
            }

            var archiveDirectory = EnsureDirectoryExists(directoryInfo.FullName, Subdirectories.Archived);
            var verifiedDirectory = EnsureDirectoryExists(directoryInfo.FullName, Subdirectories.Verified);

            var invalidStatements = new List<ARStatement>();

            foreach (var file in arCopies)
            {
                var statement = _arExtractor.Extract(file.FullName);

                if (!statement.IsValid())
                {
                    invalidStatements.Add(statement);

                    MoveFilesTo([], [file], archiveDirectory);
                }
                else
                {
                    MoveFilesTo([], [file], verifiedDirectory);

                }
            }
        }

        public void VerifyMatches(string directory)
        {
            var directoryInfo = new DirectoryInfo(directory);
            var matchedDirectory = EnsureDirectoryExists(directoryInfo.FullName, Subdirectories.Matched);

            var arCopies = new List<FileInfo>();
            var csvs = new List<FileInfo>();

            foreach (var file in directoryInfo.GetFiles($"{Subdirectories.Verified}/*", SearchOption.AllDirectories))
            {
                switch (file.Extension.ToLowerInvariant())
                {
                    case ".pdf":
                    case ".xls":
                    case ".ods":
                        arCopies.Add(file);
                        break;
                    case ".csv":
                        csvs.Add(file);
                        break;
                }
            }

            var matches = MatchFiles(arCopies, csvs);

            foreach (var match in matches)
            {
                if (match.ArFiles.Any() && match.CsvFiles.Any())
                {
                    MoveFilesTo(match.CsvFiles, match.ArFiles, matchedDirectory);
                }
            }
        }

        public IObservable<ProgressUpdate> Process(string directory)
        {
            // Replay: work starts before the caller subscribes, so a run that finishes
            // quickly (e.g. nothing to audit) must still deliver its messages.
            var subject = new ReplaySubject<ProgressUpdate>();

            Task.Run(() =>
            {
                try
                {
                    var directoryInfo = new DirectoryInfo(directory);
                    var matchedDirectory = new DirectoryInfo(Path.Combine(directoryInfo.FullName, Subdirectories.Matched));

                    var arCopies = new List<FileInfo>();
                    var csvs = new List<FileInfo>();

                    var matchedFiles = matchedDirectory.Exists
                        ? matchedDirectory.GetFiles("*", SearchOption.AllDirectories)
                        : [];

                    foreach (var file in matchedFiles)
                    {
                        switch (file.Extension.ToLowerInvariant())
                        {
                            case ".pdf":
                            case ".xls":
                            case ".ods":
                                arCopies.Add(file);
                                break;
                            case ".csv":
                                csvs.Add(file);
                                break;
                        }
                    }

                    // Nothing to audit (e.g. Verify Matches not run yet, or a stage folder
                    // was chosen instead of the month folder): say so instead of failing.
                    if (arCopies.Count == 0 && csvs.Count == 0)
                    {
                        subject.OnNext(new ProgressUpdate(
                            $"Nothing to audit: no AR or CSV files in {matchedDirectory.FullName}. " +
                            $"Choose the month folder (e.g. \"06-June 2026\") and run Verify AR Data and Verify Matches first."));
                        subject.OnCompleted();
                        return;
                    }

                    var archivedDirectory = EnsureDirectoryExists(directoryInfo.FullName, Subdirectories.Archived);
                    var processedDirectory = EnsureDirectoryExists(directoryInfo.FullName, Subdirectories.Processed);

                    var matches = MatchFiles(arCopies, csvs);
                    var statements = new List<ConsolidatedStatement>();
                    var archived = 0;
                    var skipped = 0;

                    foreach (var match in matches)
                    {
                        // Names without the Customer_MMyyyy shape (not renamed yet, or "(1)"
                        // download copies) all get an empty key and would be merged into one
                        // nameless, monthless statement: leave them for renaming instead.
                        if (match.Name.Length == 0)
                        {
                            var names = match.ArFiles.Concat(match.CsvFiles).Select(t => t.Name).ToList();
                            skipped += names.Count;
                            subject.OnNext(new ProgressUpdate(
                                $"SKIPPED {names.Count} file(s) not named Customer_MMyyyy (left in {Subdirectories.Matched}; rename them first): {string.Join(", ", names)}"));
                            continue;
                        }

                        var statement = Reconciliate(match);

                        if (statement.IsValid())
                        {
                            statements.Add(statement);
                            MoveFilesTo(match.CsvFiles, match.ArFiles, processedDirectory);
                            subject.OnNext(new ProgressUpdate($"OK {match.Name}{MissingSide(match)}"));
                        }
                        else
                        {
                            archived++;
                            MoveFilesTo(match.CsvFiles, match.ArFiles, archivedDirectory);

                            var manualOrders = statement.ARStatement.Orders.Count(t => Regex.IsMatch(t.Reference, "[A-Za-z]"));
                            subject.OnNext(new ProgressUpdate(
                                $"ARCHIVED {match.Name} ({manualOrders} manual orders in the AR statement, at most 1 allowed){MissingSide(match)}"));
                        }
                    }

                    if (statements.Count == 0)
                    {
                        subject.OnNext(new ProgressUpdate(
                            $"No statement was audited ({archived} moved to {Subdirectories.Archived}, {skipped} file(s) skipped); SOA Results and Accounting Issues were not updated."));
                        subject.OnCompleted();
                        return;
                    }

                    foreach (var statement in statements)
                    {
                        var bytes = _excelGenerator.GenerateExcel(statement);
                        var filename = Path.GetFileNameWithoutExtension(statement.Filename) + ".xlsx";

                        // An earlier audit's result is kept; the new one gets " (2)", " (3)", ...
                        var path = UniquePath(directory, filename);
                        using var filestream = new FileStream(path, FileMode.CreateNew, FileAccess.Write);
                        filestream.Write(bytes);

                        if (Path.GetFileName(path) != filename)
                        {
                            subject.OnNext(new ProgressUpdate($"{filename} already exists; saved this audit as {Path.GetFileName(path)}"));
                        }
                    }

                    if (Update(statements))
                    {
                        subject.OnNext(new ProgressUpdate($"Created {ExcelUpdater.DefaultWorkbookPath} (it did not exist yet)."));
                    }

                    subject.OnNext(new ProgressUpdate(
                        $"Audited {statements.Count} statement(s), archived {archived}, skipped {skipped} file(s); updated SOA Results and Accounting Issues."));
                    subject.OnCompleted();
                }
                catch (Exception ex)
                {
                    subject.OnError(ex);
                }
            });

            return subject;
        }

        private static string MissingSide(FileMatchResult match)
        {
            if (!match.CsvFiles.Any()) return " (no RxOffice CSV)";
            if (!match.ArFiles.Any()) return " (no AR file)";
            return "";
        }

        private static string UniquePath(string directory, string filename)
        {
            var path = Path.Combine(directory, filename);

            for (var i = 2; File.Exists(path); i++)
            {
                path = Path.Combine(directory, $"{Path.GetFileNameWithoutExtension(filename)} ({i}){Path.GetExtension(filename)}");
            }

            return path;
        }

        private static string EnsureDirectoryExists(string rootDirectory, string subdirectory)
        {
            var directory = Path.Combine(rootDirectory, subdirectory);
            Directory.CreateDirectory(directory);

            return directory;
        }

        private static void MoveFilesTo(IEnumerable<FileInfo> csvs, IEnumerable<FileInfo> arFiles, string directory)
        {
            foreach (var file in csvs)
            {
                MoveToDirectory(file, directory);
            }

            foreach (var file in arFiles)
            {
                MoveToDirectory(file, directory);
            }
        }

        private static void MoveToDirectory(FileInfo file, string directory)
        {
            var dest = Path.Combine(directory, file.Name);
            file.MoveTo(dest, overwrite: true);
        }

        // Returns true when the SOA Results workbook had to be created.
        private static bool Update(List<ConsolidatedStatement> s)
        {
            var excel = new ExcelUpdater();
            var accountingIssues = new AccountingIssuesExcelUpdater();

            var created = excel.Update(s);
            accountingIssues.Update(s);

            return created;
        }

        private static IEnumerable<FileMatchResult> MatchFiles(List<FileInfo> arCopies, List<FileInfo> csvs)
        {
            var filenames = new List<FileInfo>().Concat(arCopies).Concat(csvs);
            var lookupKeys = filenames.Select(t => BuildLookupKey(t.FullName)).Distinct().Order();

            var matches = new List<FileMatchResult>();

            foreach (var lookupKey in lookupKeys)
            {
                var matchingCsvs = csvs.Where(t => BuildLookupKey(t.FullName) == lookupKey);
                var matchingPdfs = arCopies.Where(t => BuildLookupKey(t.FullName) == lookupKey);

                matches.Add(new FileMatchResult(lookupKey, matchingCsvs, matchingPdfs));
            }

            return matches;
        }

        private static string BuildLookupKey(string fullName)
        {
            var name = Path.GetFileNameWithoutExtension(fullName);
            var regex = new Regex(@"^([\w&]+?)(?=_P\d+|$)");
            var matches = regex.Match(name);

            if (matches.Success) return matches.Groups[1].Value;
            return "";
        }

        private ConsolidatedStatement Reconciliate(FileMatchResult fileMatchResult)
        {
            var arStatement = _arExtractor.Extract(fileMatchResult.ArFiles.Select(t => t.FullName));
            var rxOfficeStatement = _rxOfficeExtractor.Extract(fileMatchResult.CsvFiles.Select(t => t.FullName));

            var statement = new ConsolidatedStatement(fileMatchResult.Name, arStatement, rxOfficeStatement);

            return statement;
        }
    }
}
