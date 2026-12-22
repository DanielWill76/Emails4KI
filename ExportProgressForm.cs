using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Threading;
using System.Windows.Forms;

public sealed class ExportExecutionResult
{
    public ExportSummary? Summary { get; set; }
    public bool NoDocumentsSelected { get; set; }
    public bool InvalidParameterConfig { get; set; }
    public bool NewOutlookDetected { get; set; }
    public bool CancelledByUser { get; set; }
    public Exception? FatalError { get; set; }
}

public sealed class ExportProgressForm : Form
{
    private readonly string[] args;
    private readonly ExportConfig config;
    private readonly CancellationTokenSource cts = new();

    private readonly Label lblStatus;
    private readonly Label lblCurrentItem;
    private readonly ProgressBar progressBar;
    private readonly Label lblCounters;
    private readonly Button btnCancel;

    private bool isFinished;

    public ExportExecutionResult Result { get; } = new();

    public ExportProgressForm(string[] args, ExportConfig config)
    {
        this.args = args;
        this.config = config;

        Text = "Emails4KI";
        Icon = Program.LoadAppIcon();
        FormBorderStyle = FormBorderStyle.FixedDialog;
        StartPosition = FormStartPosition.CenterScreen;
        MaximizeBox = false;
        MinimizeBox = true;
        ClientSize = new Size(520, 178);
        Font = new Font("Segoe UI", 9.5f);

        lblStatus = new Label
        {
            Text = "Quelle (enaio / Outlook) wird ermittelt…",
            Location = new Point(16, 16),
            Size = new Size(488, 24),
            Font = new Font("Segoe UI", 10f, FontStyle.Bold)
        };

        lblCurrentItem = new Label
        {
            Text = "Bitte warten…",
            Location = new Point(16, 44),
            Size = new Size(488, 22),
            ForeColor = SystemColors.GrayText,
            AutoEllipsis = true
        };

        progressBar = new ProgressBar
        {
            Location = new Point(16, 74),
            Size = new Size(488, 24),
            Style = ProgressBarStyle.Marquee,
            MarqueeAnimationSpeed = 30
        };

        lblCounters = new Label
        {
            Text = "Exportiert: 0   |   Übersprungen: 0   |   Fehler: 0",
            Location = new Point(16, 108),
            Size = new Size(340, 22)
        };

        btnCancel = new Button
        {
            Text = "Abbrechen",
            Location = new Point(384, 132),
            Size = new Size(120, 32)
        };
        btnCancel.Click += (_, _) => RequestCancellation();

        Controls.AddRange(new Control[]
        {
            lblStatus,
            lblCurrentItem,
            progressBar,
            lblCounters,
            btnCancel
        });

        Shown += (_, _) =>
        {
            Activate();
            StartStaExportThread();
        };

        FormClosing += (_, e) =>
        {
            if (!isFinished)
            {
                e.Cancel = true;
                RequestCancellation();
            }
        };
    }

    private void RequestCancellation()
    {
        if (cts.IsCancellationRequested || isFinished)
            return;

        cts.Cancel();
        btnCancel.Enabled = false;
        btnCancel.Text = "Wird abgebrochen…";
        lblStatus.Text = "Abbruch wird durchgeführt…";
    }

    private void StartStaExportThread()
    {
        // Dedizierter STA-Thread für enaio- und Outlook-COM-Automation:
        // Alle COM-Aufrufe laufen streng sequentiell auf einem einzigen STA-Thread (Handbuch S. 11),
        // während das WinForms-Fenster im UI-Thread reaktionsfähig bleibt.
        var worker = new Thread(RunExportOnStaThread)
        {
            IsBackground = true,
            Name = "EnaioExportStaWorker"
        };
        worker.SetApartmentState(ApartmentState.STA);
        worker.Start();
    }

    private void RunExportOnStaThread()
    {
        string? tempFileToCleanup = null;
        IEnaioClient? source = null;

        try
        {
            List<EnaioDocument> docs;
            string sourceLabel;

            if (args.Length > 0)
            {
                var enaio = new EnaioClient();
                source = enaio;
                sourceLabel = "enaio (%i)";
                LogClientConnection("enaio", enaio);
                Logger.Log("Parameter von enaio (%i) erhalten.");
                Logger.Log($"Argumente: {string.Join(", ", args)}");

                var parseResult = args.Length == 1
                    ? ParameterParser.Parse(args[0])
                    : ParameterParser.Parse(string.Join(Environment.NewLine, args));

                tempFileToCleanup = parseResult.TempFile;
                docs = ReportReceived(parseResult);

                if (docs.Count == 0 && parseResult.InvalidEntriesSkipped > 0)
                {
                    Logger.LogError($"Übergabeparameter enthielt {parseResult.InvalidEntriesSkipped} ungültige Einträge und keine gültigen Objekt-IDs (bitte %i prüfen).");
                    Result.InvalidParameterConfig = true;
                    return;
                }
            }
            else
            {
                var outlook = OutlookClient.TryAttach();
                int outlookCount = outlook?.SelectionCount ?? 0;

                var enaio = EnaioClient.TryAttach();
                string? enaioSelection = null;
                if (enaio != null)
                {
                    try
                    {
                        LogClientConnection("enaio", enaio);
                        enaioSelection = enaio.GetCurrentSelection();
                    }
                    catch (Exception ex)
                    {
                        Logger.Log($"Auswahl konnte nicht aus enaio gelesen werden: {ex.Message}");
                    }
                }

                var enaioParse = ParameterParser.Parse(enaioSelection);
                bool hasEnaio = enaio != null && enaioParse.Documents.Count > 0;
                bool hasOutlook = outlookCount > 0;

                bool useOutlook;
                if (hasEnaio && hasOutlook)
                {
                    bool? choice = AskUseOutlook(enaioParse.Documents.Count, outlookCount);
                    if (choice == null)
                    {
                        Logger.Log("Quellenauswahl vom Benutzer abgebrochen.");
                        outlook!.Dispose();
                        enaio!.Dispose();
                        Result.CancelledByUser = true;
                        return;
                    }

                    useOutlook = choice.Value;
                }
                else
                {
                    useOutlook = hasOutlook;
                }

                if (useOutlook)
                {
                    enaio?.Dispose();
                    source = outlook!;
                    sourceLabel = "Outlook";
                    LogClientConnection("Outlook", outlook!);
                    Logger.Log($"Quelle: Outlook (markierte Elemente: {outlookCount}).");
                    docs = outlook!.GetSelectedDocuments();
                }
                else
                {
                    outlook?.Dispose();
                    source = enaio;
                    sourceLabel = "enaio";
                    if (!hasEnaio)
                    {
                        bool newOutlook = OutlookClient.IsNewOutlookRunning();
                        if (newOutlook)
                            Logger.LogWarning("Hinweis: Das neue Outlook (olk.exe) wurde erkannt – COM-Zugriff wird dort nicht unterstützt.");
                        Logger.Log("Weder in enaio noch im klassischen Outlook ist etwas markiert.");
                        Result.NewOutlookDetected = newOutlook;
                        Result.NoDocumentsSelected = true;
                        return;
                    }

                    Logger.Log("Quelle: enaio (aktuelle Auswahl).");
                    tempFileToCleanup = enaioParse.TempFile;
                    docs = ReportReceived(enaioParse);
                }
            }

            if (docs.Count == 0)
            {
                Logger.Log("Keine Dokumente für den Export ausgewählt.");
                Result.NoDocumentsSelected = true;
                return;
            }

            var runner = new ExportRunner(source!, config);
            var summary = runner.Run(
                docs,
                onProgress: UpdateProgressSafe,
                cancellationToken: cts.Token);
            summary.SourceName = sourceLabel;
            Result.Summary = summary;
        }
        catch (Exception ex)
        {
            Result.FatalError = ex;
        }
        finally
        {
            source?.Dispose();

            if (!string.IsNullOrEmpty(tempFileToCleanup))
            {
                try
                {
                    if (File.Exists(tempFileToCleanup))
                    {
                        File.Delete(tempFileToCleanup);
                        Logger.Log($"Tempdatei gelöscht: {tempFileToCleanup}");
                    }
                }
                catch (Exception ex)
                {
                    Logger.Log($"Tempdatei konnte nicht gelöscht werden: {ex.Message}");
                }
            }

            FinishAndCloseSafe();
        }
    }

    private static void LogClientConnection(string clientLabel, IEnaioClient client)
    {
        string user = client.GetUserName();
        string version = client.GetClientVersion();
        if (!string.IsNullOrWhiteSpace(user) || !string.IsNullOrWhiteSpace(version))
            Logger.Log($"{clientLabel}-Verbindung: Benutzer='{user}', Version='{version}'");
    }

    private static List<EnaioDocument> ReportReceived(ParseResult parseResult)
    {
        Logger.Log($"Einträge empfangen: {parseResult.Documents.Count}" +
                   (parseResult.DuplicateEntriesSkipped > 0 ? $" (Duplikate entfernt: {parseResult.DuplicateEntriesSkipped})" : "") +
                   (parseResult.InvalidEntriesSkipped > 0 ? $" (ungültig übersprungen: {parseResult.InvalidEntriesSkipped})" : ""));
        return parseResult.Documents;
    }

    // true = Outlook, false = enaio, null = Abbrechen
    private bool? AskUseOutlook(int enaioCount, int outlookCount)
    {
        bool? choice = null;
        Invoke(new Action(() =>
        {
            using var dialog = new Form
            {
                Text = "Emails4KI – Quelle wählen",
                Icon = Program.LoadAppIcon(),
                FormBorderStyle = FormBorderStyle.FixedDialog,
                StartPosition = FormStartPosition.CenterScreen,
                MaximizeBox = false,
                MinimizeBox = false,
                ClientSize = new Size(420, 130),
                Font = Font
            };

            var label = new Label
            {
                Text = $"Es sind Elemente in enaio ({enaioCount}) und in Outlook ({outlookCount}) markiert.\n\nWelche Quelle soll exportiert werden?",
                Location = new Point(16, 16),
                Size = new Size(388, 60)
            };

            var btnEnaio = new Button { Text = $"enaio ({enaioCount})", Location = new Point(16, 84), Size = new Size(125, 32), DialogResult = DialogResult.No };
            var btnOutlook = new Button { Text = $"Outlook ({outlookCount})", Location = new Point(150, 84), Size = new Size(125, 32), DialogResult = DialogResult.Yes };
            var btnCancel = new Button { Text = "Abbrechen", Location = new Point(284, 84), Size = new Size(120, 32), DialogResult = DialogResult.Cancel };

            dialog.Controls.AddRange(new Control[] { label, btnEnaio, btnOutlook, btnCancel });
            dialog.CancelButton = btnCancel;

            var answer = dialog.ShowDialog(this);
            choice = answer switch
            {
                DialogResult.Yes => true,
                DialogResult.No => false,
                _ => null
            };
        }));
        return choice;
    }

    private void UpdateProgressSafe(ExportProgressInfo info)
    {
        if (IsDisposed || !IsHandleCreated)
            return;

        try
        {
            BeginInvoke(new Action(() =>
            {
                if (IsDisposed)
                    return;

                if (progressBar.Style != ProgressBarStyle.Continuous)
                {
                    progressBar.Style = ProgressBarStyle.Continuous;
                    progressBar.Minimum = 0;
                    progressBar.Maximum = Math.Max(1, info.TotalCount);
                }

                progressBar.Value = Math.Min(progressBar.Maximum, info.CurrentIndex);
                lblStatus.Text = $"Element {info.CurrentIndex} von {info.TotalCount} wird verarbeitet…";
                lblCurrentItem.Text = info.CurrentItemLabel;
                lblCounters.Text =
                    $"Exportiert: {info.ExportedDocuments}   |   Übersprungen: {info.SkippedDocuments}   |   Fehler: {info.FailedDocuments}";
            }));
        }
        catch
        {
            // UI-Update-Fehler beim Schließen ignorieren
        }
    }

    private void FinishAndCloseSafe()
    {
        if (IsDisposed || !IsHandleCreated)
            return;

        try
        {
            BeginInvoke(new Action(() =>
            {
                isFinished = true;
                Close();
            }));
        }
        catch
        {
            // Ignorieren
        }
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing)
            cts.Dispose();
        base.Dispose(disposing);
    }
}
