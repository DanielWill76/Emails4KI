using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
using Microsoft.Extensions.Configuration;

internal static class TestProgram
{
    private static int passed;
    private static int failed;

    static int Main(string[] args)
    {
        Logger.EnableConsoleOutput = false;

        Run("FileNameBuilder: Teams-/SharePoint-Zeichen & doppelte Trennzeichen", TestSanitizeTeamsChars);
        Run("FileNameBuilder: Reservierte Windows-Namen entschärfen", TestReservedWindowsNames);
        Run("FileNameBuilder: Mail-Dateiname mit Absender vorne, Datum, Betreff und Längenbegrenzung", TestBuildMailName);
        Run("FileNameBuilder: ResolveCollision mit Längenbegrenzung", TestResolveCollision);
        Run("FileNameBuilder: CopyFileSafe/DeleteFileSafe entfernen ReadOnly", TestCopyFileSafeReadOnly);

        Run("ExportConfig: Umgebungsvariablen, Kommentare, Defaults (MaxSelectedMails=40, Utf8Bom=true)", TestExportConfigParse);
        Run("ExportConfig: Ungültiges RunFolderPattern wirft Fehler", TestExportConfigInvalidPattern);
        Run("ExportConfig: Laufordnername behält festen Text (Regression Expor_)", TestRunFolderName);
        Run("LoggingSettings: Defaults und Konfigurationsbindung", TestLoggingSettings);

        Run("ParameterParser: Datei-Übergabe, Deduplizierung und ungültige Zeilen", TestParameterParser);
        Run("ParameterParser %i: Varianten (CRLF, BOM, Leerzeilen, Leerzeichen, Pfad mit Leerzeichen)", TestParameterParserIVariants);
        Run("ParameterParser: %o/%p/%f/%g-Inhalte (Pfade) werden nicht als ID,Typ missverstanden", TestParameterParserPathParameters);
        Run("ParameterParser: Leere/fehlende Übergabe und nicht vorhandene Datei", TestParameterParserEmpty);
        Run("EnaioClient: Prozessname (ax.exe) aus LocalServer32-Kommandozeile und Kandidatenliste", TestEnaioProcessNameDetection);

        Run("MailStyleCleaner: Betreff bereinigt AW:/WG:/Re:/Fwd:-Präfixe", TestCleanSubject);
        Run("MailStyleCleaner: Absendernamen aus Anzeigename, Adresse und Exchange-DN", TestExtractSenderName);
        Run("MailStyleCleaner: Zitatverläufe, SafeLinks, CID-Platzhalter & Leerzeilen bereinigen", TestCleanBodyQuotesAndArtifacts);
        Run("MailStyleCleaner: Signatur-Deduplizierung erhält Grußformel und kürzt Firmenblock ab Mail 2", TestSignatureDeduplication);

        Run("MailToTextConverter: EML mit Umlauten (ISO-8859-1) als UTF-8 ohne Empfänger-Header", TestConverterEmlUmlauts);
        Run("MailToTextConverter: EML nur HTML wird zu Text", TestConverterHtmlOnly);
        Run("MailToTextConverter: .mim mit message/rfc822 (MessagePart) wird entpackt", TestConverterMimMessagePart);

        Run("ExportRunner: Parallele Ordner Alle_Mails und Auswahl_meinGPT, PreferredOpenFolder", TestExportRunnerSuccess);
        Run("ExportRunner: Auswahlkriterien (Mindestlänge, Duplikate, gleiches Thema, neueste gewinnt)", TestExportRunnerCurationCriteria);
        Run("ExportRunner: Konfigurierbares Limit MaxSelectedMails mit Längen-Mix", TestExportRunnerMaxSelectedMailsLimit);
        Run("ExportRunner: Ältere enaio-Mails (.ima, RFC 822) werden exportiert", TestExportRunnerImaMail);
        Run("ExportRunner: OS.5|ECM-Container (.mim Base64) wird exportiert", TestExportRunnerMimMail);
        Run("ExportRunner: Nicht-Mail-Elemente (Outlook) und Ordner hinterlassen keinen leeren Laufordner", TestExportRunnerEmptyRunFolderRemoved);
        Run("ExportRunner: Löschflag je Archiv/Typ und System-Löschvormerkung", TestExportRunnerDeleteFlags);
        Run("ExportRunner: Markierte Ordner und Register erkennen & melden", TestExportRunnerNonDocuments);
        Run("ExportRunner: GetFiles Empty vs. Error", TestExportRunnerFileErrors);
        Run("ExportRunner: Defekte Mail landet im Fehlerordner", TestExportRunnerCorruptMail);
        Run("ExportRunner: Abbruch über CancellationToken", TestExportRunnerCancellation);

        // Live-Tests gegen einen laufenden enaio Client (nur mit --live, Markierung in enaio nötig)
        if (args.Contains("--live"))
        {
            Run("LIVE EnaioClient: GetCurrentSelection liefert ID,Typ-Liste (ref null)", TestLiveCurrentSelection);
            Run("LIVE EnaioClient: GetFiles für alle markierten Objekte", TestLiveGetFiles);
        }

        Console.WriteLine();
        Console.WriteLine($"Testergebnis: {passed} bestanden, {failed} fehlgeschlagen.");
        return failed == 0 ? 0 : 1;
    }

    private static void Run(string name, Action test)
    {
        try
        {
            test();
            passed++;
            Console.WriteLine($"[OK]   {name}");
        }
        catch (Exception ex)
        {
            failed++;
            Console.WriteLine($"[FAIL] {name}: {ex.Message}");
        }
    }

    private static void Assert(bool condition, string message)
    {
        if (!condition)
            throw new Exception(message);
    }

    private static void AssertEqual<T>(T expected, T actual, string? context = null)
    {
        if (!EqualityComparer<T>.Default.Equals(expected, actual))
            throw new Exception($"{(context != null ? context + ": " : "")}Erwartet '{expected}', erhalten '{actual}'.");
    }

    private static string CreateTempDir()
    {
        string dir = Path.Combine(Path.GetTempPath(), "Emails4KI_Tests_" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(dir);
        return dir;
    }

    private static void DeleteTempDir(string dir)
    {
        try
        {
            if (Directory.Exists(dir))
            {
                foreach (var f in Directory.EnumerateFiles(dir, "*", SearchOption.AllDirectories))
                    File.SetAttributes(f, FileAttributes.Normal);
                Directory.Delete(dir, recursive: true);
            }
        }
        catch { }
    }

    private static void TestSanitizeTeamsChars()
    {
        string sanitized = FileNameBuilder.Sanitize("..~Projekt #1 % 100 & {Test} + A/B:C..~");
        Assert(!sanitized.Contains('#'), "Enthält #");
        Assert(!sanitized.Contains('%'), "Enthält %");
        Assert(!sanitized.Contains('&'), "Enthält &");
        Assert(!sanitized.Contains('/'), "Enthält /");
        Assert(!sanitized.Contains(':'), "Enthält :");
        Assert(!sanitized.Contains("__"), "Doppelte Unterstriche");
        Assert(!sanitized.StartsWith('.') && !sanitized.EndsWith('.') && !sanitized.StartsWith('~'), "Führende/abschließende Sonderzeichen");
    }

    private static void TestReservedWindowsNames()
    {
        AssertEqual("CON_", FileNameBuilder.Sanitize("CON"));
        AssertEqual("nul_", FileNameBuilder.Sanitize("nul"));
        AssertEqual("COM1_", FileNameBuilder.Sanitize("COM1"));
        AssertEqual("LPT9.txt_", FileNameBuilder.Sanitize("LPT9.txt"));
    }

    private static void TestBuildMailName()
    {
        var date = new DateTimeOffset(2025, 3, 7, 10, 0, 0, TimeSpan.Zero);
        AssertEqual(
            "Erika Mustermann_20250307_Antrag_Änderung.txt",
            FileNameBuilder.BuildMailName("Erika Mustermann", date, "Antrag: Änderung", 140));
        AssertEqual(
            "Unbekannt_ohne-Datum_ohne-Betreff.txt",
            FileNameBuilder.BuildMailName("  ", null, "  ", 140));

        string longName = FileNameBuilder.BuildMailName("Erika Mustermann", date, new string('A', 200), 45);
        Assert(longName.Length <= 45, $"Länge {longName.Length} überschreitet 45: {longName}");
        Assert(longName.EndsWith(".txt"), "Endung fehlt");

        string tinyLimit = FileNameBuilder.BuildMailName("Sehr Langer Abteilungsname Der Stiftung", date, "Betreff", 28);
        Assert(tinyLimit.Length <= 28, $"Länge {tinyLimit.Length} überschreitet 28: {tinyLimit}");
    }

    private static void TestResolveCollision()
    {
        string dir = CreateTempDir();
        try
        {
            string baseFile = Path.Combine(dir, "Test.txt");
            File.WriteAllText(baseFile, "a");
            string c1 = FileNameBuilder.ResolveCollision(baseFile, 30);
            AssertEqual(Path.Combine(dir, "Test_1.txt"), c1);

            File.WriteAllText(c1, "b");
            string c2 = FileNameBuilder.ResolveCollision(baseFile, 30);
            AssertEqual(Path.Combine(dir, "Test_2.txt"), c2);
        }
        finally
        {
            DeleteTempDir(dir);
        }
    }

    private static void TestCopyFileSafeReadOnly()
    {
        string dir = CreateTempDir();
        try
        {
            string src = Path.Combine(dir, "src.eml");
            string dst = Path.Combine(dir, "dst.eml");
            File.WriteAllText(src, "version 1");
            File.SetAttributes(src, FileAttributes.ReadOnly);

            FileNameBuilder.CopyFileSafe(src, dst);
            Assert((File.GetAttributes(dst) & FileAttributes.ReadOnly) == 0, "Zieldatei darf nicht ReadOnly sein");

            FileNameBuilder.DeleteFileSafe(dst);
            Assert(!File.Exists(dst), "Datei wurde nicht gelöscht");
            File.SetAttributes(src, FileAttributes.Normal);
        }
        finally
        {
            DeleteTempDir(dir);
        }
    }

    private static void TestExportConfigParse()
    {
        string json = """
        {
          // Kommentar erlaubt
          "exportPath": "%TEMP%\\Emails4KITest",
          "deleteFlagFieldByType": { "65537": "zahl2", },
        }
        """;

        var cfg = ExportConfig.Parse(json);
        Assert(!cfg.ExportPath.Contains("%TEMP%"), "Umgebungsvariable wurde nicht aufgelöst");
        AssertEqual(140, cfg.MaxFileNameLength, "Default MaxFileNameLength");
        AssertEqual(true, cfg.CheckSystemDeleteFlag, "Default CheckSystemDeleteFlag");
        AssertEqual(true, cfg.Utf8Bom, "Default Utf8Bom");
        AssertEqual(true, cfg.StripQuotedHistory, "Default StripQuotedHistory");
        AssertEqual(true, cfg.DeduplicateSignatures, "Default DeduplicateSignatures");
        AssertEqual(40, cfg.MinBodyChars, "Default MinBodyChars");
        AssertEqual(40, cfg.MaxSelectedMails, "Default MaxSelectedMails");
        AssertEqual("zahl1", cfg.GetDeleteFlagField(1), "Default Löschfeld");
        AssertEqual("zahl2", cfg.GetDeleteFlagField(65537), "Löschfeld je Typ");

        var custom = ExportConfig.Parse("{ \"exportPath\": \"C:\\\\Temp\", \"maxSelectedMails\": 15, \"minBodyChars\": -5 }");
        AssertEqual(15, custom.MaxSelectedMails, "Custom MaxSelectedMails");
        AssertEqual(0, custom.MinBodyChars, "Negative MinBodyChars auf 0 begrenzt");
    }

    private static void TestRunFolderName()
    {
        var now = new DateTime(2026, 11, 27, 12, 55, 17);
        AssertEqual("Mailexport_20261127_125517", new ExportConfig().FormatRunFolderName(now));
        var cfg = ExportConfig.Parse("{ \"exportPath\": \"C:\\\\Temp\" }");
        AssertEqual("Mailexport_20261127_125517", cfg.FormatRunFolderName(now));
    }

    private static void TestExportConfigInvalidPattern()
    {
        bool threw = false;
        try
        {
            ExportConfig.Parse("{ \"exportPath\": \"C:\\\\Temp\", \"runFolderPattern\": \"yyyy'\" }");
        }
        catch (FormatException)
        {
            threw = true;
        }
        Assert(threw, "Ungültiges RunFolderPattern wurde nicht abgelehnt");
    }

    private static void TestLoggingSettings()
    {
        var empty = new ConfigurationBuilder().Build();
        var defaults = LoggingSettings.BindFrom(empty);
        AssertEqual(LoggingSettings.DefaultRetentionDays, defaults.RetentionDays, "Default RetentionDays");

        var cfg = new ConfigurationBuilder()
            .AddInMemoryCollection(new Dictionary<string, string?>
            {
                ["FileLogging:Directory"] = @"C:\Temp\Logs",
                ["FileLogging:RetentionDays"] = "7"
            })
            .Build();
        var bound = LoggingSettings.BindFrom(cfg);
        AssertEqual(7, bound.RetentionDays, "RetentionDays");
        AssertEqual(@"C:\Temp\Logs", bound.Directory, "Directory");
    }

    private static void TestParameterParser()
    {
        string dir = CreateTempDir();
        try
        {
            string file = Path.Combine(dir, "param.txt");
            File.WriteAllLines(file, new[] { "100,65537", "101,65537", "100,65537", "kaputt", "abc,1" });

            var result = ParameterParser.Parse(file);
            AssertEqual(2, result.Documents.Count, "Dokumente");
            AssertEqual(1, result.DuplicateEntriesSkipped, "Duplikate");
            AssertEqual(2, result.InvalidEntriesSkipped, "Ungültige Einträge");
            AssertEqual(file, result.TempFile);

            var direct = ParameterParser.Parse("1,2;3,4");
            AssertEqual(2, direct.Documents.Count, "Direkte Übergabe");
        }
        finally
        {
            DeleteTempDir(dir);
        }
    }

    private static void TestParameterParserIVariants()
    {
        string dir = CreateTempDir();
        try
        {
            string sub = Path.Combine(dir, "mit Leerzeichen");
            Directory.CreateDirectory(sub);

            string f1 = Path.Combine(sub, "p1.txt");
            File.WriteAllText(f1, "100,393216\r\n\r\n 101 , 393216 \r\n102,393216");
            AssertEqual(3, ParameterParser.Parse(f1).Documents.Count, "CRLF/Leerzeilen/Leerzeichen");

            string f2 = Path.Combine(dir, "p2.txt");
            File.WriteAllText(f2, "200,393216\n201,393216\n", new UTF8Encoding(true));
            AssertEqual(2, ParameterParser.Parse(f2).Documents.Count, "UTF-8 mit BOM");

            string f3 = Path.Combine(dir, "p3.txt");
            File.WriteAllLines(f3, Enumerable.Range(1, 5000).Select(i => $"{i},393216"));
            AssertEqual(5000, ParameterParser.Parse(f3).Documents.Count, "5000 Einträge");

            string f4 = Path.Combine(dir, "p4.txt");
            File.WriteAllText(f4, "2147483648,6488064");
            var big = ParameterParser.Parse(f4).Documents.Single();
            AssertEqual(2147483648L, big.Id, "ID > int");
            AssertEqual(6488064L, big.Type, "Typ");

            string f5 = Path.Combine(dir, "p5.txt");
            File.WriteAllText(f5, "1,2;3,4");
            var one = ParameterParser.Parse(f5);
            AssertEqual(0, one.Documents.Count, "`;` in Datei");
            AssertEqual(1, one.InvalidEntriesSkipped, "Ungültig");

            AssertEqual(3, ParameterParser.Parse("1,2;3,4;5,6").Documents.Count, "GetCurrentSelection-Format");
        }
        finally
        {
            DeleteTempDir(dir);
        }
    }

    private static void TestParameterParserPathParameters()
    {
        string dir = CreateTempDir();
        try
        {
            string p = Path.Combine(dir, "p.txt");
            File.WriteAllLines(p, new[] { @"Eingang\Schrank\Mail 1", @"Eingang\Schrank\Mail 2" });
            var rp = ParameterParser.Parse(p);
            AssertEqual(0, rp.Documents.Count, "%p liefert keine IDs");
            AssertEqual(2, rp.InvalidEntriesSkipped, "%p ungültig gezählt");

            string g = Path.Combine(dir, "g.txt");
            File.WriteAllLines(g, new[] { @"P:\SYSTEM\TEMP\X\CACHE\06\00\47\000E3747.ima", @"P:\SYSTEM\TEMP\X\CACHE\06\00\15\00208A15.eml" });
            var rg = ParameterParser.Parse(g);
            AssertEqual(0, rg.Documents.Count, "%g liefert keine IDs");
            AssertEqual(2, rg.InvalidEntriesSkipped, "%g ungültig gezählt");

            AssertEqual(0, ParameterParser.Parse("\"P:\\SYSTEM\\TEMP\\mit Leerzeichen\\a.eml\"").Documents.Count, "%f direkt");
            AssertEqual(0, ParameterParser.Parse(@"Eingang\Schrank\Mail 1").Documents.Count, "%o direkt");
        }
        finally
        {
            DeleteTempDir(dir);
        }
    }

    private static void TestParameterParserEmpty()
    {
        AssertEqual(0, ParameterParser.Parse(null).Documents.Count, "null");
        AssertEqual(0, ParameterParser.Parse("").Documents.Count, "leer");
        AssertEqual(0, ParameterParser.Parse("   ").Documents.Count, "Leerzeichen");
        var missing = ParameterParser.Parse(@"C:\gibt\es\nicht\param.txt");
        AssertEqual(0, missing.Documents.Count, "fehlende Datei");
        Assert(missing.TempFile == null, "TempFile darf nicht gesetzt sein");
    }

    private static void TestEnaioProcessNameDetection()
    {
        AssertEqual(
            "ax",
            EnaioClient.ExtractProcessNameFromCommandLine("\"C:\\Program Files (x86)\\OPTIMAL SYSTEMS\\enaio\\clients\\client32\\ax.exe\""));
        AssertEqual(
            "ax",
            EnaioClient.ExtractProcessNameFromCommandLine("\"C:\\Program Files (x86)\\OPTIMAL SYSTEMS\\enaio\\clients\\client32\\ax.exe\" /Automation"));
        AssertEqual(
            "ax64",
            EnaioClient.ExtractProcessNameFromCommandLine("C:\\OPTIMAL\\client64\\ax64.exe -Embedding"));

        var candidates = EnaioClient.GetCandidateProcessNames();
        Assert(candidates.Contains("ax"), "Kandidatenliste muss 'ax' (ax.exe) enthalten");
    }

    private static void TestCleanSubject()
    {
        AssertEqual("Rückfrage zum Antrag", MailStyleCleaner.CleanSubject("AW: WG: Re[2]: Fwd:  Rückfrage zum Antrag "));
        AssertEqual("Bewilligung", MailStyleCleaner.CleanSubject("Antw: Wtr: Bewilligung"));
        AssertEqual("", MailStyleCleaner.CleanSubject("AW:   "));
    }

    private static void TestExtractSenderName()
    {
        AssertEqual("Erika Mustermann", MailStyleCleaner.ExtractSenderName("Erika Mustermann", "erika@example.org", ""));
        AssertEqual("Mustermann, Erika", MailStyleCleaner.ExtractSenderName(null, null, "\"Mustermann, Erika\" <erika@example.org>"));
        AssertEqual("erika.mustermann", MailStyleCleaner.ExtractSenderName(null, "erika.mustermann@example.org", ""));
        AssertEqual("MUSTERMANN", MailStyleCleaner.ExtractSenderName(
            "/O=EXCHANGELABS/OU=EXCHANGE ADMINISTRATIVE GROUP/CN=RECIPIENTS/CN=0123456789ABCDEF0123-MUSTERMANN",
            null,
            null));
        AssertEqual("Unbekannt", MailStyleCleaner.ExtractSenderName(null, null, null));
    }

    private static void TestCleanBodyQuotesAndArtifacts()
    {
        string rawOutlookReply =
            "Hallo Max,\r\n\r\n\r\n\r\n" +
            "Von: 10:00 Uhr bis 12:00 Uhr bin ich im Termin [cid:image001.png@01DA1234].\r\n" +
            "Infos unter www.volkswagenstiftung.de <https://eur01.safelinks.protection.outlook.com/?url=https%3A%2F%2Fwww.volkswagenstiftung.de&data=05>\r\n\r\n" +
            "Viele Grüße\r\nErika\r\n\r\n" +
            "________________________________\r\n" +
            "Von: Max Beispiel <max@example.org>\r\n" +
            "Gesendet: Donnerstag, 6. März 2025 14:20\r\n" +
            "An: Erika Mustermann <erika@example.org>\r\n" +
            "Betreff: Anfrage\r\n\r\n" +
            "Hier steht der fremde Text von Max, der nicht in den Stil-Skill darf!";

        string cleaned = MailStyleCleaner.CleanBody(rawOutlookReply, stripQuotedHistory: true);
        Assert(cleaned.Contains("Von: 10:00 Uhr bis 12:00 Uhr bin ich im Termin"), "Normale Zeile mit 'Von:' wurde fälschlich abgeschnitten");
        Assert(!cleaned.Contains("cid:image001"), "CID-Platzhalter nicht entfernt");
        Assert(!cleaned.Contains("safelinks.protection.outlook.com"), "SafeLink nicht entfernt");
        Assert(!cleaned.Contains("fremde Text von Max"), "Outlook-Zitatverlauf nicht abgeschnitten");
        Assert(!cleaned.Contains("\r\n\r\n\r\n") && !cleaned.Contains("\n\n\n"), "Mehrfache Leerzeilen nicht geglättet");

        string wroteReply =
            "Gerne sende ich Ihnen die Unterlagen zu.\n\nMit freundlichen Grüßen\nErika Mustermann\n\n" +
            "Am 05.03.2025 um 09:12 schrieb Prof. Dr. Beispiel <prof@example.org>:\n> Können Sie mir die Unterlagen schicken?";
        string cleanedWrote = MailStyleCleaner.CleanBody(wroteReply, stripQuotedHistory: true);
        Assert(!cleanedWrote.Contains("schrieb Prof."), "'Am ... schrieb'-Einleitung nicht entfernt");
        Assert(!cleanedWrote.Contains("Können Sie mir"), "Zitattext nicht entfernt");
    }

    private static void TestSignatureDeduplication()
    {
        const string vwsFooter = "VolkswagenStiftung\nKastanienallee 35\n30519 Hannover\nTel.: +49 511 8381-0";

        string body1 = MailStyleCleaner.CleanBody(
            "Sehr geehrter Herr Dr. Beispiel,\n\nvielen Dank für die ausführlichen Unterlagen zu Ihrem Vorhaben. Wir melden uns kommende Woche.\n\n" +
            "Mit freundlichen Grüßen\nErika Mustermann\n\n" + vwsFooter);

        string body2 = MailStyleCleaner.CleanBody(
            "Hallo Max,\n\npasst bei dir der Donnerstag um 14 Uhr für unsere kurze Vorbesprechung zum neuen Projektantrag?\n\n" +
            "Viele Grüße\nErika\n\n" + vwsFooter);

        var s1 = MailStyleCleaner.SplitSignature(body1);
        var s2 = MailStyleCleaner.SplitSignature(body2);

        var list = new List<PreparedMailCandidate>
        {
            new()
            {
                Mail = new MailContent { Subject = "Vorhaben", Date = new DateTimeOffset(2026, 5, 10, 10, 0, 0, TimeSpan.Zero) },
                CleanSubject = "Vorhaben",
                CleanBody = body1,
                SubstantiveBody = s1.SubstantiveBody,
                SignatureFooter = s1.SignatureFooter
            },
            new()
            {
                Mail = new MailContent { Subject = "Termin", Date = new DateTimeOffset(2026, 5, 9, 10, 0, 0, TimeSpan.Zero) },
                CleanSubject = "Termin",
                CleanBody = body2,
                SubstantiveBody = s2.SubstantiveBody,
                SignatureFooter = s2.SignatureFooter
            }
        };

        var selected = MailStyleCleaner.SelectForMeinGpt(list, minBodyChars: 40, maxSelectedMails: 40, deduplicateSignatures: true);
        AssertEqual(2, selected.Count);

        // Mail 1 behält die komplette Signatur
        Assert(selected[0].BodyForSelection.Contains("Kastanienallee 35"), "Mail 1 muss die vollständige Signatur behalten");

        // Mail 2 behält "Viele Grüße / Erika", verliert aber den wiederholten VWS-Adressblock
        Assert(selected[1].BodyForSelection.Contains("Viele Grüße"), "Mail 2 muss die persönliche Grußformel behalten");
        Assert(selected[1].BodyForSelection.Contains("Erika"), "Mail 2 muss den Namen behalten");
        Assert(!selected[1].BodyForSelection.Contains("Kastanienallee 35"), "Mail 2 darf den wiederholten Firmenblock nicht mehr enthalten");
    }

    // Quoted-Printable mit ISO-8859-1: Umlaute müssen als echtes UTF-8 in der TXT landen
    private const string EmlUmlauts =
        "From: =?iso-8859-1?Q?J=FCrgen_M=FCller?= <j.mueller@example.org>\r\n" +
        "To: Anna <anna@example.org>\r\n" +
        "Cc: Bob <bob@example.org>\r\n" +
        "Date: Fri, 07 Mar 2025 10:15:00 +0100\r\n" +
        "Subject: =?iso-8859-1?Q?AW:_Gr=FC=DFe_aus_K=F6ln?=\r\n" +
        "MIME-Version: 1.0\r\n" +
        "Content-Type: text/plain; charset=iso-8859-1\r\n" +
        "Content-Transfer-Encoding: quoted-printable\r\n\r\n" +
        "Sehr geehrte Damen und Herren,\r\n\r\nvielen Dank f=FCr Ihre Nachricht aus K=F6ln =E4=F6=FC =DF - sch=F6ne Gr=FC=DFe!\r\n";

    private static string WriteEml(string dir, string name, string content)
    {
        string path = Path.Combine(dir, name);
        File.WriteAllBytes(path, Encoding.Latin1.GetBytes(content));
        return path;
    }

    private static void TestConverterEmlUmlauts()
    {
        string dir = CreateTempDir();
        try
        {
            string eml = WriteEml(dir, "a.eml", EmlUmlauts);
            string txt = Path.Combine(dir, "a.txt");
            MailToTextConverter.WriteText(eml, txt, utf8Bom: true);

            byte[] bytes = File.ReadAllBytes(txt);
            Assert(bytes.Length > 3 && bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF, "UTF-8-BOM fehlt");

            string text = File.ReadAllText(txt, Encoding.UTF8);
            Assert(text.Contains("Betreff: Grüße aus Köln"), $"Betreff mit bereinigtem AW: und Umlauten fehlt: {text}");
            Assert(!text.Contains("An: Anna"), "Empfängeradresse darf nicht im Text stehen");
            Assert(!text.Contains("Cc: Bob"), "Cc-Adresse darf nicht im Text stehen");
            Assert(!text.Contains("Von: Jürgen"), "Von-Zeile darf nicht im Text stehen");
            Assert(text.Contains("äöü ß - schöne Grüße!"), "Textkörper mit Umlauten fehlt");

            var parsed = MailToTextConverter.Read(eml);
            AssertEqual("Jürgen Müller", parsed.SenderName, "SenderName aus EML");

            MailToTextConverter.WriteText(eml, txt, utf8Bom: false);
            Assert(File.ReadAllBytes(txt)[0] != 0xEF, "BOM trotz Utf8Bom=false");
        }
        finally
        {
            DeleteTempDir(dir);
        }
    }

    private static void TestConverterHtmlOnly()
    {
        string dir = CreateTempDir();
        try
        {
            string eml = WriteEml(dir, "h.eml",
                "From: a@example.org\r\nTo: b@example.org\r\nSubject: Test\r\nDate: Fri, 07 Mar 2025 10:15:00 +0100\r\n" +
                "MIME-Version: 1.0\r\nContent-Type: text/html; charset=utf-8\r\n\r\n<html><body><p>Hallo <b>Welt</b></p></body></html>");
            var mail = MailToTextConverter.Read(eml);
            Assert(mail.Body.Contains("Hallo Welt"), $"HTML nicht umgewandelt: '{mail.Body}'");
            Assert(!mail.Body.Contains('<'), "HTML-Tags im Text");
        }
        finally
        {
            DeleteTempDir(dir);
        }
    }

    private static void TestConverterMimMessagePart()
    {
        string dir = CreateTempDir();
        try
        {
            string rawMim =
                "MIME-Version: 1.0\r\n" +
                "Content-Type: multipart/mixed; boundary=\"B1\"\r\n\r\n" +
                "--B1\r\n" +
                "Content-Type: message/rfc822\r\n\r\n" +
                "From: Erika Mustermann <erika@example.org>\r\n" +
                "To: Max <max@example.org>\r\n" +
                "Subject: Eingebettete RFC822-Mail\r\n" +
                "Date: Fri, 07 Mar 2025 10:15:00 +0100\r\n" +
                "Content-Type: text/plain; charset=utf-8\r\n\r\n" +
                "Dies ist der Inhalt einer message/rfc822-eingebetteten Mail mit ausreichend Länge.\r\n" +
                "--B1--\r\n";

            string path = Path.Combine(dir, "rfc822.mim");
            File.WriteAllText(path, rawMim, Encoding.UTF8);

            var mail = MailToTextConverter.Read(path);
            AssertEqual("Erika Mustermann", mail.SenderName);
            AssertEqual("Eingebettete RFC822-Mail", mail.Subject);
            Assert(mail.Body.Contains("message/rfc822-eingebetteten Mail"), "Eingebetteter Body fehlt");
        }
        finally
        {
            DeleteTempDir(dir);
        }
    }

    private static void TestExportRunnerSuccess()
    {
        string dir = CreateTempDir();
        try
        {
            string exportDir = Path.Combine(dir, "export");
            string src = WriteEml(dir, "cache_1.eml", EmlUmlauts);
            File.SetAttributes(src, FileAttributes.ReadOnly);

            var fake = new FakeEnaioClient();
            fake.AddDoc(10, 65537, "Mail 1", new Dictionary<string, string>(), FileFetchResult.Ok(new List<string> { src }));

            var summary = new ExportRunner(fake, CreateTestConfig(exportDir))
                .Run(new[] { new EnaioDocument { Id = 10, Type = 65537 } });

            AssertEqual(1, summary.ExportedDocuments);
            AssertEqual(1, summary.ExportedFiles);
            AssertEqual(1, summary.SelectedFiles);
            AssertEqual(0, summary.FailedDocuments);
            AssertEqual(summary.SelectedFolder, summary.PreferredOpenFolder, "PreferredOpenFolder muss Auswahl_meinGPT sein");

            var allFiles = Directory.GetFiles(summary.AllMailsFolder);
            var selFiles = Directory.GetFiles(summary.SelectedFolder);
            AssertEqual(1, allFiles.Length, "Dateien in Alle_Mails");
            AssertEqual(1, selFiles.Length, "Dateien in Auswahl_meinGPT");
            AssertEqual("Jürgen Müller_20250307_Grüße aus Köln.txt", Path.GetFileName(selFiles[0]));
            Assert(!Directory.Exists(Path.Combine(summary.RunFolder, "_work")), "_work wurde nicht entfernt");
            Assert(!Directory.Exists(summary.ErrorFolder), "_fehler darf nicht existieren");
            Assert(File.Exists(src), "enaio-Quelldatei darf nicht angetastet werden");
            File.SetAttributes(src, FileAttributes.Normal);
        }
        finally
        {
            DeleteTempDir(dir);
        }
    }

    private static void TestExportRunnerCurationCriteria()
    {
        string dir = CreateTempDir();
        try
        {
            string exportDir = Path.Combine(dir, "export");

            // 1. Ältere Mail zum Thema "Projektbericht" -> soll wegen neuerer Mail zum gleichen Thema nicht in Auswahl landen
            string mOldTopic = WriteUtf8Eml(dir, "m1.eml", "Erika Mustermann <e@example.org>", "Projektbericht", "05 Mar 2025 09:00:00 +0100",
                "Hallo zusammen, hier ist die ältere Nachricht zum Projektbericht mit genügend Text für die Prüfung.");

            // 2. Neuere Mail zum selben Thema ("AW: Projektbericht") -> gewinnt für dieses Thema!
            string mNewTopic = WriteUtf8Eml(dir, "m2.eml", "Erika Mustermann <e@example.org>", "AW: Projektbericht", "08 Mar 2025 14:00:00 +0100",
                "Hallo zusammen, vielen Dank für die Rückmeldungen – ich habe den Projektbericht entsprechend aktualisiert.");

            // 3. Zu kurze Mail ("Danke!" + lange Signatur + langer Zitatverlauf) -> nur in Alle_Mails, nicht in Auswahl_meinGPT
            string mShort = WriteUtf8Eml(dir, "m3.eml", "Erika Mustermann <e@example.org>", "Kurze Info", "09 Mar 2025 10:00:00 +0100",
                "Danke!\r\n\r\nViele Grüße\r\nErika\r\n\r\nVolkswagenStiftung\r\nKastanienallee 35\r\n30519 Hannover\r\n\r\n" +
                "-----Ursprüngliche Nachricht-----\r\nVon: Max\r\nHier steht ganz viel zitierter Fremdtext, der nicht mitzählen darf.");

            // 4. Exaktes Text-Duplikat zu Mail 2 (aber anderer Betreff) -> Duplikat-Filter greift
            string mDup = WriteUtf8Eml(dir, "m4.eml", "Erika Mustermann <e@example.org>", "Kopie Bericht", "07 Mar 2025 11:00:00 +0100",
                "Hallo zusammen, vielen Dank für die Rückmeldungen – ich habe den Projektbericht entsprechend aktualisiert.");

            var fake = new FakeEnaioClient();
            fake.AddDoc(1, 65537, "M1", new(), FileFetchResult.Ok(new() { mOldTopic }));
            fake.AddDoc(2, 65537, "M2", new(), FileFetchResult.Ok(new() { mNewTopic }));
            fake.AddDoc(3, 65537, "M3", new(), FileFetchResult.Ok(new() { mShort }));
            fake.AddDoc(4, 65537, "M4", new(), FileFetchResult.Ok(new() { mDup }));

            var summary = new ExportRunner(fake, CreateTestConfig(exportDir)).Run(new[]
            {
                new EnaioDocument { Id = 1, Type = 65537 },
                new EnaioDocument { Id = 2, Type = 65537 },
                new EnaioDocument { Id = 3, Type = 65537 },
                new EnaioDocument { Id = 4, Type = 65537 }
            });

            AssertEqual(4, summary.ExportedFiles, "Alle 4 Mails müssen in Alle_Mails liegen");
            AssertEqual(1, summary.SelectedFiles, "Genau 1 kuratierte Mail in Auswahl_meinGPT");
            AssertEqual(1, summary.FilteredTooShort, "Zu kurz");
            AssertEqual(1, summary.FilteredDuplicates, "Duplikat");
            AssertEqual(1, summary.FilteredSameTopic, "Gleiches Thema");

            string selectedFile = Directory.GetFiles(summary.SelectedFolder).Single();
            AssertEqual("Erika Mustermann_20250308_Projektbericht.txt", Path.GetFileName(selectedFile), "Neuere Mail muss gewinnen");
        }
        finally
        {
            DeleteTempDir(dir);
        }
    }

    private static void TestExportRunnerMaxSelectedMailsLimit()
    {
        string dir = CreateTempDir();
        try
        {
            string exportDir = Path.Combine(dir, "export");
            var fake = new FakeEnaioClient();
            var docs = new List<EnaioDocument>();

            for (int i = 1; i <= 6; i++)
            {
                int repeat = i <= 2 ? 1 : (i <= 4 ? 6 : 16);
                string body = string.Join(" ", Enumerable.Repeat($"Dies ist individueller Satz Nummer {i} mit abwechslungsreichem Inhalt für den Testlauf.", repeat));
                string path = WriteUtf8Eml(dir, $"lim_{i}.eml", "Erika Mustermann <e@example.org>", $"Thema {i}", $"0{i} Mar 2025 10:00:00 +0100", body);
                fake.AddDoc(i, 65537, $"Mail {i}", new(), FileFetchResult.Ok(new() { path }));
                docs.Add(new EnaioDocument { Id = i, Type = 65537 });
            }

            var cfg = CreateTestConfig(exportDir);
            cfg.MaxSelectedMails = 3;

            var summary = new ExportRunner(fake, cfg).Run(docs);
            AssertEqual(6, summary.ExportedFiles, "Alle_Mails");
            AssertEqual(3, summary.SelectedFiles, "Auswahl_meinGPT auf MaxSelectedMails=3 begrenzt");
            AssertEqual(3, summary.FilteredOverLimit, "FilteredOverLimit");
            AssertEqual(3, Directory.GetFiles(summary.SelectedFolder).Length, "Dateien auf Platte in Auswahl_meinGPT");
        }
        finally
        {
            DeleteTempDir(dir);
        }
    }

    private static string WriteUtf8Eml(string dir, string fileName, string from, string subject, string dateRfc, string body)
    {
        string content =
            $"From: {from}\r\n" +
            "To: Empfaenger <empfaenger@example.org>\r\n" +
            $"Date: Fri, {dateRfc}\r\n" +
            $"Subject: {subject}\r\n" +
            "MIME-Version: 1.0\r\n" +
            "Content-Type: text/plain; charset=utf-8\r\n\r\n" +
            body + "\r\n";

        string path = Path.Combine(dir, fileName);
        File.WriteAllText(path, content, new UTF8Encoding(false));
        return path;
    }

    private static void TestExportRunnerEmptyRunFolderRemoved()
    {
        string dir = CreateTempDir();
        try
        {
            var fake = new FakeEnaioClient();
            fake.AddDoc(1, 0, "Termin", new Dictionary<string, string>(), FileFetchResult.NoFiles());
            fake.SetKind(1, 0, EnaioObjectKind.OtherItem, "Termin");

            var summary = new ExportRunner(fake, CreateTestConfig(Path.Combine(dir, "export")))
                .Run(new[] { new EnaioDocument { Id = 1, Type = 0 } });

            AssertEqual(0, summary.ExportedFiles);
            AssertEqual(1, summary.SkippedNonDocuments);
            AssertEqual(0, summary.FailedDocuments);
            Assert(!Directory.Exists(summary.RunFolder), "Leerer Laufordner muss bei 0 Dateien wieder gelöscht werden");
        }
        finally
        {
            DeleteTempDir(dir);
        }
    }

    private static void TestExportRunnerMimMail()
    {
        string dir = CreateTempDir();
        try
        {
            string exportDir = Path.Combine(dir, "export");
            string inner = "From: \"Mueller, J\" <j@example.org>\r\nTo: a@example.org\r\nSubject: Gr\u00FC\u00DFe\r\nDate: 14.12.2006\r\n" +
                "Content-Type: text/plain;\r\nContent-Transfer-Encoding: 8bit\r\n\r\nSch\u00F6ne Gr\u00FC\u00DFe und herzlichen Dank f\u00FCr die gute Zusammenarbeit im Projekt!\r\n";
            string b64 = Convert.ToBase64String(Encoding.Latin1.GetBytes(inner), Base64FormattingOptions.InsertLineBreaks);
            string outer = "MIME-Version: 1.0\r\nContent-Type: Multipart/Mixed; boundary=\"Mark=_1\"\r\n\r\n--Mark=_1\r\n" +
                "Content-Type: Application/Octet-stream; name=\"X.mim\"; type=Unknown\r\nContent-Transfer-Encoding: BASE64\r\n\r\n" +
                b64 + "\r\n--Mark=_1--\r\n";
            string src = WriteEml(dir, "0001DD64.mim", outer);

            var fake = new FakeEnaioClient();
            fake.AddDoc(11, 393216, "Mim-Mail", new Dictionary<string, string>(), FileFetchResult.Ok(new List<string> { src }));

            var summary = new ExportRunner(fake, CreateTestConfig(exportDir))
                .Run(new[] { new EnaioDocument { Id = 11, Type = 393216 } });

            AssertEqual(1, summary.ExportedFiles);
            AssertEqual(1, summary.SelectedFiles);
            AssertEqual(0, summary.UnsupportedDocuments);
            string text = File.ReadAllText(Directory.GetFiles(summary.SelectedFolder)[0]);
            if (!text.Contains("Schöne Grüße"))
                throw new Exception("Umlaute im .mim-Inhalt fehlen: " + text);
        }
        finally
        {
            DeleteTempDir(dir);
        }
    }

    private static void TestExportRunnerImaMail()
    {
        string dir = CreateTempDir();
        try
        {
            string exportDir = Path.Combine(dir, "export");
            string src = WriteEml(dir, "000E3747.ima", EmlUmlauts);

            var fake = new FakeEnaioClient();
            fake.AddDoc(10, 393216, "Alte Mail", new Dictionary<string, string>(), FileFetchResult.Ok(new List<string> { src }));

            var summary = new ExportRunner(fake, CreateTestConfig(exportDir))
                .Run(new[] { new EnaioDocument { Id = 10, Type = 393216 } });

            AssertEqual(1, summary.ExportedFiles);
            AssertEqual(1, summary.SelectedFiles);
            AssertEqual(0, summary.SkippedNonDocuments);
            AssertEqual(0, summary.Issues.Count, "Hinweise");
            AssertEqual(1, Directory.GetFiles(summary.AllMailsFolder).Length, "Dateien in Alle_Mails");
            AssertEqual(1, Directory.GetFiles(summary.SelectedFolder).Length, "Dateien in Auswahl_meinGPT");
        }
        finally
        {
            DeleteTempDir(dir);
        }
    }

    private static void TestLiveCurrentSelection()
    {
        using var enaio = new EnaioClient();
        string sel = enaio.GetCurrentSelection();
        Assert(!string.IsNullOrWhiteSpace(sel), "Keine Auswahl geliefert (in enaio Objekte markieren)");
        Assert(ParameterParser.Parse(sel).Documents.Count > 0, "Auswahl nicht parsebar: " + sel);
    }

    private static void TestLiveGetFiles()
    {
        using var enaio = new EnaioClient();
        var docs = ParameterParser.Parse(enaio.GetCurrentSelection()).Documents;
        foreach (var d in docs)
        {
            var r = enaio.GetFiles(d);
            Assert(r.Status == FileFetchStatus.Success, $"GetFiles {d.Id}/{d.Type}: {r.Status} {r.ErrorMessage}");
        }
    }

    private static void TestExportRunnerDeleteFlags()
    {
        string dir = CreateTempDir();
        try
        {
            string src = WriteEml(dir, "m.eml", EmlUmlauts);
            var fake = new FakeEnaioClient();
            var files = FileFetchResult.Ok(new List<string> { src });

            fake.AddDoc(1, 65537, "A", new Dictionary<string, string> { ["zahl1"] = "1" }, files);
            fake.AddDoc(2, 65537, "B", new Dictionary<string, string> { ["zahl1"] = "ja" }, files);
            fake.AddDoc(3, 65537, "C", new Dictionary<string, string> { ["zahl1"] = "0" }, files, systemDeleteMarked: true);
            fake.AddDoc(4, 65538, "D", new Dictionary<string, string> { ["zahl2"] = "1" }, files);
            fake.AddDoc(5, 65537, "E", new Dictionary<string, string> { ["zahl1"] = "0" }, files);

            var config = CreateTestConfig(Path.Combine(dir, "export"));
            config.DeleteFlagFieldByType["65538"] = "zahl2";

            var summary = new ExportRunner(fake, config).Run(new[]
            {
                new EnaioDocument { Id = 1, Type = 65537 },
                new EnaioDocument { Id = 2, Type = 65537 },
                new EnaioDocument { Id = 3, Type = 65537 },
                new EnaioDocument { Id = 4, Type = 65538 },
                new EnaioDocument { Id = 5, Type = 65537 }
            });

            AssertEqual(3, summary.SkippedDeleteFlag, "Löschflag");
            AssertEqual(1, summary.SkippedSystemDelete, "System-Löschvormerkung");
            AssertEqual(1, summary.ExportedDocuments, "Exportiert");
        }
        finally
        {
            DeleteTempDir(dir);
        }
    }

    private static void TestExportRunnerNonDocuments()
    {
        string dir = CreateTempDir();
        try
        {
            var fake = new FakeEnaioClient();
            fake.SetKind(20, 1, EnaioObjectKind.Folder, "Schrank");
            fake.SetKind(21, 2, EnaioObjectKind.Register, "Register");

            var summary = new ExportRunner(fake, CreateTestConfig(Path.Combine(dir, "export")))
                .Run(new[] { new EnaioDocument { Id = 20, Type = 1 }, new EnaioDocument { Id = 21, Type = 2 } });

            AssertEqual(2, summary.SkippedNonDocuments);
            AssertEqual(0, summary.ExportedDocuments);
            Assert(summary.Issues.All(i => i.Kind == ExportIssueKind.NonDocument), "Falsche Issue-Art");
            Assert(!Directory.Exists(summary.RunFolder), "Leerer Laufordner muss gelöscht sein");
        }
        finally
        {
            DeleteTempDir(dir);
        }
    }

    private static void TestExportRunnerFileErrors()
    {
        string dir = CreateTempDir();
        try
        {
            var fake = new FakeEnaioClient();
            fake.AddDoc(30, 65537, "Leer", new Dictionary<string, string>(), FileFetchResult.NoFiles());
            fake.AddDoc(31, 65537, "Fehler", new Dictionary<string, string>(), FileFetchResult.Fail(-7, "Typ unbekannt"));

            var summary = new ExportRunner(fake, CreateTestConfig(Path.Combine(dir, "export")))
                .Run(new[] { new EnaioDocument { Id = 30, Type = 65537 }, new EnaioDocument { Id = 31, Type = 65537 } });

            AssertEqual(1, summary.EmptyDocuments);
            AssertEqual(1, summary.FailedDocuments);
            AssertEqual(0, summary.ExportedDocuments);
        }
        finally
        {
            DeleteTempDir(dir);
        }
    }

    private static void TestExportRunnerCorruptMail()
    {
        string dir = CreateTempDir();
        try
        {
            string bad = Path.Combine(dir, "bad.msg");
            File.WriteAllText(bad, "das ist keine msg-Datei");

            var fake = new FakeEnaioClient();
            fake.AddDoc(40, 65537, "Defekt", new Dictionary<string, string>(), FileFetchResult.Ok(new List<string> { bad }));

            var summary = new ExportRunner(fake, CreateTestConfig(Path.Combine(dir, "export")))
                .Run(new[] { new EnaioDocument { Id = 40, Type = 65537 } });

            AssertEqual(1, summary.FailedDocuments);
            AssertEqual(0, summary.ExportedDocuments);
            AssertEqual(1, summary.FilesMovedToErrorFolder);
            AssertEqual(1, Directory.GetFiles(summary.ErrorFolder).Length, "Dateien im Fehlerordner");
            Assert(Directory.Exists(summary.RunFolder), "Laufordner mit _fehler muss erhalten bleiben");
            Assert(!Directory.Exists(Path.Combine(summary.RunFolder, "_work")), "_work wurde nicht entfernt");
        }
        finally
        {
            DeleteTempDir(dir);
        }
    }

    private static void TestExportRunnerCancellation()
    {
        string dir = CreateTempDir();
        try
        {
            var fake = new FakeEnaioClient();
            using var cts = new CancellationTokenSource();
            cts.Cancel();

            var summary = new ExportRunner(fake, CreateTestConfig(Path.Combine(dir, "export")))
                .Run(new[] { new EnaioDocument { Id = 70, Type = 65537 } }, cancellationToken: cts.Token);

            Assert(summary.WasCancelled, "Abbruch wurde nicht erkannt");
            AssertEqual(0, summary.ExportedDocuments);
        }
        finally
        {
            DeleteTempDir(dir);
        }
    }

    private static ExportConfig CreateTestConfig(string exportDir) => new()
    {
        ExportPath = exportDir,
        DeleteFlagField = "zahl1",
        CheckSystemDeleteFlag = true,
        MaxFileNameLength = 140
    };

    private sealed class FakeEnaioClient : IEnaioClient
    {
        private readonly Dictionary<(long, long), Dictionary<string, string>> metadata = new();
        private readonly Dictionary<(long, long), FileFetchResult> files = new();
        private readonly Dictionary<(long, long), EnaioObjectKind> kinds = new();
        private readonly Dictionary<(long, long), string> titles = new();
        private readonly HashSet<(long, long)> systemDeleted = new();

        public void AddDoc(
            long id,
            long type,
            string title,
            Dictionary<string, string> meta,
            FileFetchResult fileResult,
            bool systemDeleteMarked = false)
        {
            metadata[(id, type)] = new Dictionary<string, string>(meta, StringComparer.OrdinalIgnoreCase);
            files[(id, type)] = fileResult;
            kinds[(id, type)] = EnaioObjectKind.Document;
            titles[(id, type)] = title;
            if (systemDeleteMarked)
                systemDeleted.Add((id, type));
        }

        public void SetKind(long id, long type, EnaioObjectKind kind, string title)
        {
            kinds[(id, type)] = kind;
            titles[(id, type)] = title;
        }

        public string GetUserName() => "TestUser";
        public string GetClientVersion() => "12.0.0.0";
        public string GetCurrentSelection() => "";
        public EnaioObjectKind GetObjectKind(EnaioDocument doc) => kinds.GetValueOrDefault((doc.Id, doc.Type), EnaioObjectKind.Document);
        public string? GetObjectTitle(EnaioDocument doc) => titles.GetValueOrDefault((doc.Id, doc.Type));
        public bool IsMarkedForSystemDelete(EnaioDocument doc) => systemDeleted.Contains((doc.Id, doc.Type));
        public Dictionary<string, string> GetMetadata(long id, long type) => metadata[(id, type)];
        public FileFetchResult GetFiles(EnaioDocument doc) => files[(doc.Id, doc.Type)];
        public EnaioDocument GetFolderFromDocument(EnaioDocument doc) => throw new NotSupportedException();
        public void Dispose() { }
    }
}
