using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;

public enum ExportIssueKind
{
    Error,
    Warning,
    NonDocument
}

public class ExportIssue
{
    public long DocumentId { get; init; }
    public string DisplayName { get; init; } = "";
    public ExportIssueKind Kind { get; init; }
    public string Message { get; init; } = "";
}

public class ExportProgressInfo
{
    public int CurrentIndex { get; init; }
    public int TotalCount { get; init; }
    public string CurrentItemLabel { get; init; } = "";
    public int ExportedDocuments { get; init; }
    public int SkippedDocuments { get; init; }
    public int FailedDocuments { get; init; }
}

public class ExportSummary
{
    public string SourceName { get; set; } = "";
    public int TotalDocuments { get; set; }
    public int ExportedDocuments { get; set; }
    public int ExportedFiles { get; set; }
    public int SelectedFiles { get; set; }

    public int FilteredTooShort { get; set; }
    public int FilteredDuplicates { get; set; }
    public int FilteredSameTopic { get; set; }
    public int FilteredOverLimit { get; set; }

    public int SkippedDeleteFlag { get; set; }
    public int SkippedSystemDelete { get; set; }
    public int SkippedNonDocuments { get; set; }

    public int EmptyDocuments { get; set; }
    public int UnsupportedDocuments { get; set; }
    public int FailedDocuments { get; set; }
    public bool WasCancelled { get; set; }
    public bool WasCleanedUp { get; set; }
    public int CleanedUpFiles { get; set; }
    public int CleanedUpDirectories { get; set; }

    public string RunFolder { get; set; } = "";
    public string AllMailsFolder { get; set; } = "";
    public string SelectedFolder { get; set; } = "";
    public string ErrorFolder { get; set; } = "";
    public int FilesMovedToErrorFolder { get; set; }

    public List<string> CreatedFiles { get; } = new();
    public List<string> CreatedDirectories { get; } = new();
    public List<ExportIssue> Issues { get; } = new();

    public int TotalSkippedDelete => SkippedDeleteFlag + SkippedSystemDelete;
    public int TotalFilteredFromSelection => FilteredTooShort + FilteredDuplicates + FilteredSameTopic + FilteredOverLimit;
    public bool HasWarningsOrErrors => FailedDocuments > 0 || SkippedNonDocuments > 0 || Issues.Count > 0;

    /// <summary>
    /// Bevorzugt den kuratierten Ordner "Auswahl_meinGPT"; fällt auf "Alle_Mails" bzw. den Laufordner zurück.
    /// </summary>
    public string PreferredOpenFolder
    {
        get
        {
            if (!string.IsNullOrWhiteSpace(SelectedFolder) && Directory.Exists(SelectedFolder))
                return SelectedFolder;
            if (!string.IsNullOrWhiteSpace(AllMailsFolder) && Directory.Exists(AllMailsFolder))
                return AllMailsFolder;
            return RunFolder;
        }
    }

    public string FormatFilterReasonsSummary()
    {
        var parts = new List<string>();
        if (FilteredTooShort > 0)
            parts.Add($"{FilteredTooShort} zu kurz");
        if (FilteredSameTopic > 0)
            parts.Add($"{FilteredSameTopic} gleiches Thema");
        if (FilteredDuplicates > 0)
            parts.Add($"{FilteredDuplicates} Duplikat{(FilteredDuplicates == 1 ? "" : "e")}");
        if (FilteredOverLimit > 0)
            parts.Add($"{FilteredOverLimit} über Limit");
        return string.Join(", ", parts);
    }
}

public class ExportRunner
{
    private static readonly string[] MailExtensions = { ".eml", ".msg", ".ima", ".mim" }; // .ima = ältere enaio-Mails (RFC 822), .mim = altes OS.5|ECM-Containerformat

    private readonly IEnaioClient enaio;
    private readonly ExportConfig config;

    public ExportRunner(IEnaioClient enaio, ExportConfig config)
    {
        this.enaio = enaio;
        this.config = config;
    }

    public ExportSummary Run(
        IReadOnlyList<EnaioDocument> docs,
        Action<ExportProgressInfo>? onProgress = null,
        CancellationToken cancellationToken = default)
    {
        var summary = new ExportSummary { TotalDocuments = docs.Count };

        string runFolder = Path.Combine(config.ExportPath, config.FormatRunFolderName(DateTime.Now));
        runFolder = ResolveUniqueDirectory(runFolder);
        string workFolder = Path.Combine(runFolder, "_work");
        string allMailsFolder = Path.Combine(runFolder, "Alle_Mails");
        string selectedFolder = Path.Combine(runFolder, "Auswahl_meinGPT");
        string errorFolder = Path.Combine(runFolder, "_fehler");

        summary.RunFolder = runFolder;
        summary.AllMailsFolder = allMailsFolder;
        summary.SelectedFolder = selectedFolder;
        summary.ErrorFolder = errorFolder;

        EnsureDirectoryTracked(workFolder, summary);
        Logger.Log($"Laufordner: {runFolder}");

        var candidates = new List<PreparedMailCandidate>();
        var utf8Encoding = new UTF8Encoding(config.Utf8Bom);
        int mailNumber = 0;

        try
        {
            for (int index = 0; index < docs.Count; index++)
            {
                if (cancellationToken.IsCancellationRequested)
                {
                    summary.WasCancelled = true;
                    Logger.Log("Export durch Benutzer abgebrochen.");
                    break;
                }

                var doc = docs[index];
                string? title = enaio.GetObjectTitle(doc);
                string displayName = string.IsNullOrWhiteSpace(title)
                    ? $"Dokument {doc.Id}"
                    : $"{title} (ID {doc.Id})";
                string uiLabel = !string.IsNullOrWhiteSpace(title) ? title : "Mail wird geladen…";
                int current = index + 1;

                ReportProgress(onProgress, current, docs.Count, uiLabel, summary);

                try
                {
                    ProcessDocument(
                        doc,
                        displayName,
                        workFolder,
                        allMailsFolder,
                        errorFolder,
                        utf8Encoding,
                        ref mailNumber,
                        candidates,
                        summary,
                        label => ReportProgress(onProgress, current, docs.Count, label, summary));
                }
                catch (Exception ex)
                {
                    summary.FailedDocuments++;
                    Logger.LogError($"Fehler bei {displayName}: {ex.Message}", ex);
                    AddIssue(summary, doc, displayName, ExportIssueKind.Error, ex.Message);
                }

                ReportProgress(onProgress, current, docs.Count, uiLabel, summary);
            }

            if (!summary.WasCancelled && candidates.Count > 0)
            {
                WriteCuratedSelection(candidates, selectedFolder, utf8Encoding, summary);
            }
        }
        finally
        {
            RemoveWorkFolder(workFolder);

            // Falls keine einzige Datei im Laufordner verblieben ist (z. B. nur Ordner/gelöschte Mails markiert),
            // den leeren Laufordner direkt wieder entfernen.
            RemoveEmptyRunFolderIfUnused(runFolder, summary);
        }

        return summary;
    }

    private void ProcessDocument(
        EnaioDocument doc,
        string displayName,
        string workFolder,
        string allMailsFolder,
        string errorFolder,
        UTF8Encoding utf8Encoding,
        ref int mailNumber,
        List<PreparedMailCandidate> candidates,
        ExportSummary summary,
        Action<string> reportLabel)
    {
        var kind = enaio.GetObjectKind(doc);
        if (kind == EnaioObjectKind.Folder || kind == EnaioObjectKind.Register)
        {
            string kindText = kind == EnaioObjectKind.Folder ? "Ordner" : "Register";
            string msg = $"{kindText} kann nicht direkt exportiert werden – bitte die enthaltenen E-Mails markieren.";
            Logger.LogWarning($"{displayName}: {msg}");
            summary.SkippedNonDocuments++;
            AddIssue(summary, doc, displayName, ExportIssueKind.NonDocument, msg);
            return;
        }

        if (kind == EnaioObjectKind.OtherItem)
        {
            const string otherMsg = "Element ist keine E-Mail (z. B. Termin, Besprechungsanfrage oder Bericht) und wurde übersprungen.";
            Logger.LogWarning($"{displayName}: {otherMsg}");
            summary.SkippedNonDocuments++;
            AddIssue(summary, doc, displayName, ExportIssueKind.NonDocument, otherMsg);
            return;
        }

        var docMeta = enaio.GetMetadata(doc.Id, doc.Type);

        string deleteFlagField = config.GetDeleteFlagField(doc.Type);
        if (docMeta.TryGetValue(deleteFlagField, out string? deleteFlag) && IsTruthyDeleteFlag(deleteFlag))
        {
            Logger.Log($"{displayName} wird übersprungen (Löschmarkierung {deleteFlagField}).");
            summary.SkippedDeleteFlag++;
            return;
        }

        if (config.CheckSystemDeleteFlag && enaio.IsMarkedForSystemDelete(doc))
        {
            Logger.Log($"{displayName} wird übersprungen (in enaio zum Löschen vorgemerkt).");
            summary.SkippedSystemDelete++;
            return;
        }

        var fileResult = enaio.GetFiles(doc);
        if (fileResult.Status == FileFetchStatus.Empty)
        {
            Logger.Log($"{displayName} hat keinen Dateiinhalt.");
            summary.EmptyDocuments++;
            return;
        }

        if (fileResult.Status == FileFetchStatus.Error)
        {
            string err = fileResult.ErrorMessage ?? $"Datei konnte nicht geladen werden (Code {fileResult.ErrorCode}).";
            Logger.LogError($"Fehler bei {displayName}: {err}");
            summary.FailedDocuments++;
            AddIssue(summary, doc, displayName, ExportIssueKind.Error, err);
            return;
        }

        int converted = 0;
        int unsupported = 0;
        int emptyAfterClean = 0;
        bool failed = false;

        foreach (string sourceFile in fileResult.Files)
        {
            string ext = Path.GetExtension(sourceFile);
            if (!MailExtensions.Contains(ext, StringComparer.OrdinalIgnoreCase))
            {
                string msg = $"Datei '{Path.GetFileName(sourceFile)}' ist keine E-Mail (.eml/.msg/.ima/.mim) und wurde übersprungen.";
                Logger.LogWarning($"{displayName}: {msg}");
                AddIssue(summary, doc, displayName, ExportIssueKind.Warning, msg);
                unsupported++;
                continue;
            }

            mailNumber++;
            string workCopy = Path.Combine(workFolder, $"{mailNumber:D4}{ext.ToLowerInvariant()}");

            try
            {
                FileNameBuilder.CopyFileSafe(sourceFile, workCopy);

                var mail = MailToTextConverter.Read(workCopy);
                string cleanSubject = MailStyleCleaner.CleanSubject(mail.Subject);
                string cleanBody = MailStyleCleaner.CleanBody(mail.Body, config.StripQuotedHistory);

                if (string.IsNullOrWhiteSpace(cleanBody))
                {
                    FileNameBuilder.DeleteFileSafe(workCopy);
                    if (string.IsNullOrWhiteSpace(mail.Body))
                    {
                        Logger.LogWarning($"{displayName} enthält keinen lesbaren Textkörper und wurde übersprungen.");
                        emptyAfterClean++;
                    }
                    else
                    {
                        Logger.Log($"{displayName} enthält nach Abzug des Zitatverlaufs keinen eigenen Text und wurde übersprungen.");
                        summary.FilteredTooShort++;
                        emptyAfterClean++;
                    }
                    continue;
                }

                EnsureDirectoryTracked(allMailsFolder, summary);
                string txtName = FileNameBuilder.BuildMailName(mail.SenderName, mail.Date, cleanSubject, config.MaxFileNameLength);
                reportLabel(txtName);

                string allTarget = FileNameBuilder.ResolveCollision(Path.Combine(allMailsFolder, txtName), config.MaxFileNameLength);
                File.WriteAllText(allTarget, MailToTextConverter.FormatPrepared(cleanSubject, cleanBody), utf8Encoding);
                summary.CreatedFiles.Add(allTarget);

                var sigSplit = MailStyleCleaner.SplitSignature(cleanBody);
                candidates.Add(new PreparedMailCandidate
                {
                    Mail = mail,
                    CleanSubject = cleanSubject,
                    CleanBody = cleanBody,
                    SubstantiveBody = sigSplit.SubstantiveBody,
                    SignatureFooter = sigSplit.SignatureFooter,
                    AllMailsPath = allTarget
                });

                FileNameBuilder.DeleteFileSafe(workCopy);
                converted++;
                summary.ExportedFiles++;
                Logger.Log($"Exportiert (Alle_Mails): {allTarget}");
            }
            catch (Exception ex)
            {
                failed = true;
                Logger.LogError($"Konvertierung fehlgeschlagen bei {displayName}: {ex.Message}", ex);
                AddIssue(summary, doc, displayName, ExportIssueKind.Error, $"Konvertierung fehlgeschlagen: {ex.Message}");
                MoveToErrorFolder(workCopy, errorFolder, summary);
            }
        }

        if (failed)
            summary.FailedDocuments++;
        else if (converted > 0)
            summary.ExportedDocuments++;
        else if (unsupported > 0)
            summary.UnsupportedDocuments++;
        else if (emptyAfterClean > 0)
            summary.EmptyDocuments++;
        else
            summary.EmptyDocuments++;
    }

    private void WriteCuratedSelection(
        List<PreparedMailCandidate> candidates,
        string selectedFolder,
        UTF8Encoding utf8Encoding,
        ExportSummary summary)
    {
        var newestFirst = candidates
            .OrderByDescending(c => c.Mail.Date ?? DateTimeOffset.MinValue)
            .ToList();

        var selected = MailStyleCleaner.SelectForMeinGpt(
            newestFirst,
            config.MinBodyChars,
            config.MaxSelectedMails,
            config.DeduplicateSignatures);

        summary.FilteredTooShort += newestFirst.Count(c => c.ExclusionReason == MailExclusionReason.TooShort);
        summary.FilteredDuplicates = newestFirst.Count(c => c.ExclusionReason == MailExclusionReason.DuplicateBody);
        summary.FilteredSameTopic = newestFirst.Count(c => c.ExclusionReason == MailExclusionReason.SameTopic);
        summary.FilteredOverLimit = newestFirst.Count(c => c.ExclusionReason == MailExclusionReason.OverLimit);

        if (selected.Count == 0)
        {
            Logger.Log("Keine E-Mail erfüllte die Auswahlkriterien für Auswahl_meinGPT (alle konvertierten Mails liegen in Alle_Mails).");
            return;
        }

        EnsureDirectoryTracked(selectedFolder, summary);

        foreach (var item in selected)
        {
            string txtName = FileNameBuilder.BuildMailName(
                item.Mail.SenderName,
                item.Mail.Date,
                item.CleanSubject,
                config.MaxFileNameLength);

            string selTarget = FileNameBuilder.ResolveCollision(Path.Combine(selectedFolder, txtName), config.MaxFileNameLength);
            File.WriteAllText(selTarget, MailToTextConverter.FormatPrepared(item.CleanSubject, item.BodyForSelection), utf8Encoding);
            summary.CreatedFiles.Add(selTarget);
            summary.SelectedFiles++;
            Logger.Log($"Ausgewählt (Auswahl_meinGPT): {selTarget}");
        }
    }

    private static void MoveToErrorFolder(string workCopy, string errorFolder, ExportSummary summary)
    {
        try
        {
            if (!File.Exists(workCopy))
                return;

            EnsureDirectoryTracked(errorFolder, summary);
            string target = FileNameBuilder.ResolveCollision(Path.Combine(errorFolder, Path.GetFileName(workCopy)));
            File.Move(workCopy, target);
            summary.FilesMovedToErrorFolder++;
            Logger.Log($"Original in Fehlerordner verschoben: {target}");
        }
        catch (Exception ex)
        {
            Logger.LogWarning($"Original konnte nicht in den Fehlerordner verschoben werden: {ex.Message}");
        }
    }

    private static void RemoveWorkFolder(string workFolder)
    {
        try
        {
            if (Directory.Exists(workFolder))
                Directory.Delete(workFolder, recursive: true);
        }
        catch (Exception ex)
        {
            Logger.LogWarning($"Arbeitsordner konnte nicht entfernt werden: {ex.Message}");
        }
    }

    private static void RemoveEmptyRunFolderIfUnused(string runFolder, ExportSummary summary)
    {
        if (summary.ExportedFiles > 0 || summary.FilesMovedToErrorFolder > 0)
            return;

        try
        {
            if (Directory.Exists(runFolder) && IsDirectoryEmpty(runFolder))
            {
                Directory.Delete(runFolder, recursive: false);
                Logger.Log($"Leerer Laufordner wieder entfernt: {runFolder}");
            }
        }
        catch (Exception ex)
        {
            Logger.LogWarning($"Leerer Laufordner konnte nicht entfernt werden: {ex.Message}");
        }
    }

    private static string ResolveUniqueDirectory(string path)
    {
        if (!Directory.Exists(path))
            return path;

        int i = 1;
        while (Directory.Exists($"{path}_{i}"))
            i++;
        return $"{path}_{i}";
    }

    private static void AddIssue(ExportSummary summary, EnaioDocument doc, string displayName, ExportIssueKind kind, string message)
    {
        summary.Issues.Add(new ExportIssue
        {
            DocumentId = doc.Id,
            DisplayName = displayName,
            Kind = kind,
            Message = message
        });
    }

    private static void ReportProgress(
        Action<ExportProgressInfo>? onProgress,
        int currentIndex,
        int totalCount,
        string itemLabel,
        ExportSummary summary)
    {
        onProgress?.Invoke(new ExportProgressInfo
        {
            CurrentIndex = currentIndex,
            TotalCount = totalCount,
            CurrentItemLabel = itemLabel,
            ExportedDocuments = summary.ExportedDocuments,
            SkippedDocuments = summary.TotalSkippedDelete + summary.SkippedNonDocuments,
            FailedDocuments = summary.FailedDocuments
        });
    }

    /// <summary>
    /// Entfernt nach einem Abbruch ausschließlich die in diesem Durchlauf neu erstellten Dateien
    /// sowie anschließend leer gewordene, neu angelegte Verzeichnisse.
    /// Bereits zuvor vorhandene Dateien und Bestandsordner bleiben unberührt.
    /// </summary>
    public static void CleanupCreatedArtifacts(ExportSummary summary)
    {
        int deletedFiles = 0;
        foreach (string file in summary.CreatedFiles)
        {
            try
            {
                if (File.Exists(file))
                {
                    var attrs = File.GetAttributes(file);
                    if ((attrs & FileAttributes.ReadOnly) != 0)
                        File.SetAttributes(file, attrs & ~FileAttributes.ReadOnly);

                    File.Delete(file);
                    deletedFiles++;
                    Logger.Log($"Aufgeräumt (Datei entfernt): {file}");
                }
            }
            catch (Exception ex)
            {
                Logger.Log($"Aufräumen fehlgeschlagen für Datei '{file}': {ex.Message}");
            }
        }

        int deletedDirs = 0;
        var dirsDeepestFirst = new List<string>(summary.CreatedDirectories);
        dirsDeepestFirst.Sort((a, b) => b.Length.CompareTo(a.Length));

        foreach (string dir in dirsDeepestFirst)
        {
            try
            {
                if (Directory.Exists(dir) && IsDirectoryEmpty(dir))
                {
                    Directory.Delete(dir, recursive: false);
                    deletedDirs++;
                    Logger.Log($"Aufgeräumt (leerer Ordner entfernt): {dir}");
                }
            }
            catch (Exception ex)
            {
                Logger.Log($"Aufräumen fehlgeschlagen für Ordner '{dir}': {ex.Message}");
            }
        }

        summary.CleanedUpFiles = deletedFiles;
        summary.CleanedUpDirectories = deletedDirs;
        summary.WasCleanedUp = true;

        Logger.Log($"Aufräumen abgeschlossen: {deletedFiles} neu erstellte Datei(en) und {deletedDirs} leere(r) Ordner entfernt.");
    }

    private static void EnsureDirectoryTracked(string path, ExportSummary summary)
    {
        if (string.IsNullOrWhiteSpace(path))
            return;

        string fullPath = Path.GetFullPath(path).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
        if (Directory.Exists(fullPath))
            return;

        var missingSegments = new Stack<string>();
        string? current = fullPath;
        while (!string.IsNullOrEmpty(current) && !Directory.Exists(current))
        {
            missingSegments.Push(current);
            var parent = Directory.GetParent(current);
            if (parent == null)
                break;
            current = parent.FullName.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
        }

        while (missingSegments.Count > 0)
        {
            string dirToCreate = missingSegments.Pop();
            Directory.CreateDirectory(dirToCreate);
            if (!summary.CreatedDirectories.Contains(dirToCreate, StringComparer.OrdinalIgnoreCase))
                summary.CreatedDirectories.Add(dirToCreate);
        }
    }

    private static bool IsDirectoryEmpty(string path)
    {
        using var enumerator = Directory.EnumerateFileSystemEntries(path).GetEnumerator();
        return !enumerator.MoveNext();
    }

    private static bool IsTruthyDeleteFlag(string? rawValue)
    {
        if (string.IsNullOrWhiteSpace(rawValue))
            return false;

        string value = rawValue.Trim().ToLowerInvariant();
        return value == "1" || value == "ja" || value == "true";
    }
}
