using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;

/// <summary>
/// Liefert die im laufenden Outlook (classic) markierten E-Mails über COM-Automation (Late Binding)
/// und stellt sie über <see cref="IEnaioClient"/> dem bestehenden Export zur Verfügung.
/// Jede Mail wird als .msg in einen Temp-Ordner gespeichert.
/// </summary>
public class OutlookClient : IEnaioClient
{
    private const int OlMail = 43;
    private const int OlMsgFormat = 3;

    private dynamic? app;
    private readonly List<object> items = new();
    private readonly string tempFolder = Path.Combine(Path.GetTempPath(), "Emails4KI_outlook_" + Guid.NewGuid().ToString("N"));

    private OutlookClient(object comApp)
    {
        app = comApp;
        ReadSelection();
    }

    public int SelectionCount => items.Count;

    /// <summary>Verbindet sich nur mit einem bereits laufenden Outlook (classic); startet es nie selbst.</summary>
    public static OutlookClient? TryAttach()
    {
        try
        {
            if (CLSIDFromProgID("Outlook.Application", out Guid clsid) != 0)
                return null;
            if (GetActiveObject(ref clsid, IntPtr.Zero, out object running) != 0 || running == null)
                return null;
            return new OutlookClient(running);
        }
        catch (Exception ex)
        {
            Logger.Log($"Outlook-Verbindung nicht möglich: {ex.Message}");
            return null;
        }
    }

    /// <summary>Prüft, ob in der aktuellen Benutzersitzung das neue Outlook (olk.exe) ohne COM-Unterstützung läuft.</summary>
    public static bool IsNewOutlookRunning()
    {
        try
        {
            int currentSession = Process.GetCurrentProcess().SessionId;
            var processes = Process.GetProcessesByName("olk");
            try
            {
                foreach (var p in processes)
                {
                    if (p.SessionId == currentSession)
                        return true;
                }
            }
            finally
            {
                foreach (var p in processes)
                    p.Dispose();
            }
        }
        catch
        {
            // Nicht-kritisch
        }

        return false;
    }

    [DllImport("ole32.dll")]
    private static extern int CLSIDFromProgID([MarshalAs(UnmanagedType.LPWStr)] string progId, out Guid clsid);

    [DllImport("oleaut32.dll")]
    private static extern int GetActiveObject(ref Guid rclsid, IntPtr reserved, [MarshalAs(UnmanagedType.IUnknown)] out object ppunk);

    private void ReadSelection()
    {
        object? explorerObj = null;
        object? selectionObj = null;
        try
        {
            explorerObj = app!.ActiveExplorer();
            if (explorerObj == null)
                return;

            dynamic explorer = explorerObj;
            selectionObj = explorer.Selection;
            if (selectionObj == null)
                return;

            dynamic selection = selectionObj;
            int count = Convert.ToInt32(selection.Count);
            for (int i = 1; i <= count; i++)
                items.Add(selection[i]);
        }
        catch (Exception ex)
        {
            Logger.Log($"Outlook-Auswahl konnte nicht gelesen werden: {ex.Message}");
            ReleaseAllItems();
        }
        finally
        {
            ReleaseCom(selectionObj);
            ReleaseCom(explorerObj);
        }
    }

    public List<EnaioDocument> GetSelectedDocuments()
    {
        var docs = new List<EnaioDocument>();
        for (int i = 0; i < items.Count; i++)
            docs.Add(new EnaioDocument { Id = i + 1, Type = 0 });
        return docs;
    }

    private dynamic? ItemOf(EnaioDocument doc) =>
        doc.Id >= 1 && doc.Id <= items.Count ? items[(int)doc.Id - 1] : null;

    public string GetUserName()
    {
        object? sessionObj = null;
        object? currentUserObj = null;
        try
        {
            sessionObj = app!.Session;
            if (sessionObj == null)
                return string.Empty;

            dynamic session = sessionObj;
            currentUserObj = session.CurrentUser;
            if (currentUserObj == null)
                return string.Empty;

            dynamic currentUser = currentUserObj;
            return Convert.ToString(currentUser.Name) ?? string.Empty;
        }
        catch
        {
            return string.Empty;
        }
        finally
        {
            ReleaseCom(currentUserObj);
            ReleaseCom(sessionObj);
        }
    }

    public string GetClientVersion()
    {
        try { return Convert.ToString(app!.Version) ?? string.Empty; }
        catch { return string.Empty; }
    }

    public string GetCurrentSelection() => string.Empty;

    public EnaioObjectKind GetObjectKind(EnaioDocument doc)
    {
        try
        {
            dynamic? item = ItemOf(doc);
            if (item == null)
                return EnaioObjectKind.Unknown;
            return Convert.ToInt32(item.Class) == OlMail ? EnaioObjectKind.Document : EnaioObjectKind.OtherItem;
        }
        catch
        {
            return EnaioObjectKind.OtherItem;
        }
    }

    public string? GetObjectTitle(EnaioDocument doc)
    {
        try
        {
            string subject = (Convert.ToString(ItemOf(doc)?.Subject) ?? string.Empty).Trim();
            return string.IsNullOrWhiteSpace(subject) ? null : subject;
        }
        catch
        {
            return null;
        }
    }

    public bool IsMarkedForSystemDelete(EnaioDocument doc) => false;

    public Dictionary<string, string> GetMetadata(long id, long type) =>
        new(StringComparer.OrdinalIgnoreCase);

    public FileFetchResult GetFiles(EnaioDocument doc)
    {
        try
        {
            dynamic? item = ItemOf(doc);
            if (item == null)
                return FileFetchResult.Fail(-1, "Outlook-Element nicht gefunden.");

            Directory.CreateDirectory(tempFolder);
            string path = Path.Combine(tempFolder, $"{doc.Id:D4}.msg");
            item.SaveAs(path, OlMsgFormat);
            return FileFetchResult.Ok(new List<string> { path });
        }
        catch (Exception ex)
        {
            return FileFetchResult.Fail(-1, $"Outlook-Mail konnte nicht gespeichert werden: {ex.Message}");
        }
    }

    public EnaioDocument GetFolderFromDocument(EnaioDocument doc) =>
        throw new NotSupportedException("Für Outlook-Mails gibt es keinen enaio-Ordner.");

    public void Dispose()
    {
        ReleaseAllItems();
        ReleaseCom(app);
        app = null;

        try
        {
            if (Directory.Exists(tempFolder))
                Directory.Delete(tempFolder, recursive: true);
        }
        catch (Exception ex)
        {
            Logger.Log($"Outlook-Temp-Ordner konnte nicht gelöscht werden: {ex.Message}");
        }
    }

    private void ReleaseAllItems()
    {
        foreach (var item in items)
            ReleaseCom(item);
        items.Clear();
    }

    private static void ReleaseCom(object? comObj)
    {
        if (comObj != null && Marshal.IsComObject(comObj))
        {
            try { Marshal.ReleaseComObject(comObj); } catch { }
        }
    }
}
