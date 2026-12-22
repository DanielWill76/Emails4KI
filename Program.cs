using System;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Threading;
using System.Windows.Forms;

class Program
{
    [STAThread]
    static int Main(string[] args)
    {
        // Legacy-Codepages (Windows-1252 etc.) für alte .msg/.eml-Dateien bereitstellen
        System.Text.Encoding.RegisterProvider(System.Text.CodePagesEncodingProvider.Instance);

        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);
        Application.SetHighDpiMode(HighDpiMode.PerMonitorV2);

        // Doppelstart-Schutz (verhindert parallele COM-Zugriffe bei Doppelklick auf Netzlaufwerk)
        using var singleInstanceMutex = new Mutex(initiallyOwned: true, @"Local\Emails4KI_SingleInstance", out bool createdNew);
        if (!createdNew)
        {
            MessageBox.Show(
                "Emails4KI wird bereits ausgeführt.\n\nBitte warten Sie, bis der laufende Export abgeschlossen ist.",
                "Emails4KI",
                MessageBoxButtons.OK,
                MessageBoxIcon.Information);
            return 0;
        }

        Logger.EnableConsoleOutput = false;

        AppDomain.CurrentDomain.UnhandledException += (_, eventArgs) =>
        {
            if (eventArgs.ExceptionObject is Exception unhandledEx)
                Logger.LogUnhandledException("Unbehandelte Ausnahme (AppDomain)", unhandledEx);
        };

        Application.ThreadException += (_, eventArgs) =>
        {
            Logger.LogUnhandledException("Unbehandelte UI-Ausnahme (WinForms)", eventArgs.Exception);
        };

        try
        {
            var baseDir = AppContext.BaseDirectory;
            var configuration = ExportConfig.BuildConfiguration(baseDir);
            Logger.Init(configuration, baseDir);

            var config = ExportConfig.LoadFromConfiguration(configuration);

            string rawVersion = Assembly.GetExecutingAssembly()
                .GetCustomAttribute<AssemblyInformationalVersionAttribute>()?.InformationalVersion
                ?? Assembly.GetExecutingAssembly().GetName().Version?.ToString()
                ?? "1.2.0";
            string appVersion = rawVersion.Split('+')[0];

            Logger.Log($"Emails4KI v{appVersion} (GUI) – Export gestartet.");
            Logger.Log($"Konfiguration ({ExportConfig.ConfigFileName}): ExportPath='{config.ExportPath}', MaxSelectedMails={config.MaxSelectedMails}, MinBodyChars={config.MinBodyChars}, Utf8Bom={config.Utf8Bom}");
            Logger.Log("--------------------------------------------------");

            ExportExecutionResult executionResult;
            using (var progressForm = new ExportProgressForm(args, config))
            {
                Application.Run(progressForm);
                executionResult = progressForm.Result;
            }

            if (executionResult.FatalError != null)
                throw executionResult.FatalError;

            if (executionResult.CancelledByUser)
                return 0;

            if (executionResult.InvalidParameterConfig)
            {
                MessageBox.Show(
                    "Die vom enaio Client übergebenen Parameter enthalten keine gültigen Objekt-IDs.\n\nBitte prüfen Sie in der Zusatzprogramm-Einrichtung, ob der Übergabeparameter %i eingetragen ist.",
                    "Emails4KI – Ungültige Übergabe",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
                return 2;
            }

            if (executionResult.NoDocumentsSelected || executionResult.Summary == null)
            {
                string newOutlookHint = executionResult.NewOutlookDetected
                    ? "\n\nHinweis: Das neue Outlook (olk.exe) unterstützt keinen direkten Export. Bitte nutzen Sie das klassische Outlook oder exportieren Sie die E-Mails aus dem enaio Client."
                    : "";

                MessageBox.Show(
                    $"Es wurden weder im enaio Client noch im klassischen Outlook Elemente ausgewählt.\n\nBitte markieren Sie zuerst die gewünschten E-Mails und starten Sie das Programm erneut.{newOutlookHint}",
                    "Emails4KI",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
                return 0;
            }

            var summary = executionResult.Summary;
            LogSummary(summary);

            if (summary.WasCancelled && summary.CreatedFiles.Count > 0)
            {
                int newCount = summary.CreatedFiles.Count;
                string fileWord = newCount == 1 ? "neu erstellte Datei" : "neu erstellte Dateien";

                var cleanupChoice = MessageBox.Show(
                    $"Der Export wurde abgebrochen.\n\nSollen die {newCount} in diesem Durchlauf {fileWord} (sowie dadurch leere Ordner) wieder entfernt werden?",
                    "Emails4KI – Aufräumen",
                    MessageBoxButtons.YesNo,
                    MessageBoxIcon.Question,
                    MessageBoxDefaultButton.Button1);

                if (cleanupChoice == DialogResult.Yes)
                    ExportRunner.CleanupCreatedArtifacts(summary);
            }

            string targetFolder = summary.PreferredOpenFolder;
            bool canAutoOpen = config.AutoOpenExportFolders &&
                               !summary.WasCancelled &&
                               !string.IsNullOrWhiteSpace(targetFolder) &&
                               Directory.Exists(targetFolder);

            bool shouldOpenFolders;
            using (var summaryForm = new ExportSummaryForm(
                summary,
                Logger.CurrentLogPath,
                defaultAutoOpenFolders: canAutoOpen))
            {
                summaryForm.ShowDialog();
                shouldOpenFolders = summaryForm.ShouldOpenExportFoldersOnClose;
            }

            if (shouldOpenFolders)
                OpenExportFolder(summary.PreferredOpenFolder);

            return summary.FailedDocuments > 0 ? 1 : 0;
        }
        catch (Exception ex)
        {
            Logger.EnsureFallbackInitialized(AppContext.BaseDirectory);
            Logger.LogCritical("Kritischer Fehler beim Export", ex);
            string logHint = !string.IsNullOrWhiteSpace(Logger.CurrentLogPath)
                ? $"\n\nProtokoll: {Logger.CurrentLogPath}"
                : "";

            MessageBox.Show(
                $"Der Export konnte nicht durchgeführt werden:\n\n{ex.Message}{logHint}",
                "Emails4KI – Fehler",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
            return 2;
        }
        finally
        {
            Logger.Close();
        }
    }

    private static void LogSummary(ExportSummary summary)
    {
        Logger.Log(summary.WasCancelled ? "Export abgebrochen." : "Export abgeschlossen.");
        Logger.Log("--------------------------------------------------");
        Logger.Log($"Elemente für die Verarbeitung: {summary.TotalDocuments}");
        Logger.Log($"Konvertiert (Alle_Mails): {summary.ExportedFiles} Datei(en) aus {summary.ExportedDocuments} Eintrag/Einträgen");
        Logger.Log($"Ausgewählt (Auswahl_meinGPT): {summary.SelectedFiles} Datei(en)");
        if (summary.TotalFilteredFromSelection > 0)
            Logger.Log($"Nur in Alle_Mails belassen: {summary.TotalFilteredFromSelection} ({summary.FormatFilterReasonsSummary()})");
        Logger.Log($"Übersprungen (Löschmarkierung Feld): {summary.SkippedDeleteFlag}");
        Logger.Log($"Übersprungen (enaio Löschvormerkung): {summary.SkippedSystemDelete}");
        if (summary.SkippedNonDocuments > 0)
            Logger.LogWarning($"Übersprungen (Ordner/Register/Nicht-Mail): {summary.SkippedNonDocuments}");
        Logger.Log($"Elemente ohne eigenen Textinhalt: {summary.EmptyDocuments}");
        if (summary.UnsupportedDocuments > 0)
            Logger.LogWarning($"Elemente mit nicht unterstütztem Dateiformat: {summary.UnsupportedDocuments}");
        if (summary.FailedDocuments > 0)
            Logger.LogError($"Elemente mit Fehlern: {summary.FailedDocuments}");
        else
            Logger.Log($"Elemente mit Fehlern: {summary.FailedDocuments}");
        Logger.Log("--------------------------------------------------");
    }

    internal static System.Drawing.Icon? LoadAppIcon()
    {
        try
        {
            return System.Drawing.Icon.ExtractAssociatedIcon(Application.ExecutablePath);
        }
        catch
        {
            return null;
        }
    }

    internal static void OpenExportFolder(string folder)
    {
        try
        {
            if (!string.IsNullOrWhiteSpace(folder) && Directory.Exists(folder))
            {
                Process.Start(new ProcessStartInfo
                {
                    FileName = "explorer.exe",
                    Arguments = $"\"{folder}\"",
                    UseShellExecute = true
                });
            }
        }
        catch (Exception ex)
        {
            Logger.LogWarning($"Explorer konnte nicht geöffnet werden: {ex.Message}");
        }
    }
}
