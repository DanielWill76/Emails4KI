using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using MimeKit;

public sealed class SignatureSplitResult
{
    public string FullBody { get; init; } = "";
    public string BodyWithoutSignatureFooter { get; init; } = "";
    public string SubstantiveBody { get; init; } = "";
    public string SignatureFooter { get; init; } = "";
}

public enum MailExclusionReason
{
    None,
    TooShort,
    DuplicateBody,
    SameTopic,
    OverLimit
}

public sealed class PreparedMailCandidate
{
    public MailContent Mail { get; init; } = new();
    public string CleanSubject { get; init; } = "";
    public string CleanBody { get; init; } = "";
    public string BodyForSelection { get; set; } = "";
    public string SubstantiveBody { get; init; } = "";
    public string SignatureFooter { get; init; } = "";
    public string AllMailsPath { get; set; } = "";
    public MailExclusionReason ExclusionReason { get; set; } = MailExclusionReason.None;
}

/// <summary>
/// Bereitet E-Mails gezielt für den meinGPT-Skill "e-mail-stil-vorlagen" auf:
/// - Entfernt Antwort-/Weiterleitungspräfixe im Betreff (AW:/WG:/Re:/Fwd:)
/// - Schneidet zitierte Mailverläufe, Weiterleitungen und technische Artefakte ab
/// - Trennt persönliche Grußformel vom wiederholten Firmen-Signaturblock
/// - Wählt abwechslungsreiche, gehaltvolle Mails für den Ordner "Auswahl_meinGPT" aus
/// </summary>
public static class MailStyleCleaner
{
    private static readonly Regex SubjectPrefixRegex = new(
        @"^\s*((?:AW|WG|Antw|Wtr|Re|Fwd|FW|SV|VS)(?:\s*\[\d+\])?\s*:\s*)+",
        RegexOptions.IgnoreCase | RegexOptions.Compiled);

    private static readonly Regex InlineCidRegex = new(
        @"(\[cid:[^\]]+\]|<cid:[^>]+>)",
        RegexOptions.IgnoreCase | RegexOptions.Compiled);

    private static readonly Regex SafeLinksBracketRegex = new(
        @"\s*<https?://[a-zA-Z0-9.-]*safelinks\.protection\.outlook\.com/[^>]*>",
        RegexOptions.IgnoreCase | RegexOptions.Compiled);

    private static readonly Regex DuplicateAngleUrlRegex = new(
        @"(?<label>(?:https?://|www\.)\S+?)/?\s*<https?://(?<target>\S+?)/?>",
        RegexOptions.IgnoreCase | RegexOptions.Compiled);

    private static readonly Regex ClassicSeparatorLineRegex = new(
        @"^\s*-{2,}\s*(Ursprüngliche Nachricht|Original Message|Weitergeleitete Nachricht|Forwarded message|Urspr\.\s*Nachricht|Begin forwarded message)",
        RegexOptions.IgnoreCase | RegexOptions.Compiled);

    private static readonly Regex HorizontalRuleRegex = new(
        @"^\s*(_{8,}|\*{8,}|-{8,})\s*$",
        RegexOptions.Compiled);

    private static readonly Regex TeamsBlockStartRegex = new(
        @"^\s*(Microsoft Teams[- ](Besprechung|Meeting)|Jetzt an der Besprechung teilnehmen|Join the meeting now)\s*$",
        RegexOptions.IgnoreCase | RegexOptions.Compiled);

    private static readonly Regex QuoteHeaderStartRegex = new(
        @"^\s*\*?(Von|From|Absender)\*?\s*:\s*\S",
        RegexOptions.IgnoreCase | RegexOptions.Compiled);

    private static readonly Regex QuoteHeaderFollowLineRegex = new(
        @"^\s*\*?(Gesendet|Sent|Datum|Date|An|To|Cc|Kopie|Betreff|Subject)\*?\s*:",
        RegexOptions.IgnoreCase | RegexOptions.Compiled);

    private static readonly Regex WroteSingleLineRegex = new(
        @"^\s*(Am|On)\s+.{5,160}\s(schrieb|wrote)\b.*:\s*$",
        RegexOptions.IgnoreCase | RegexOptions.Compiled);

    private static readonly Regex WroteFirstLineHintRegex = new(
        @"^\s*(Am\s+\d{1,2}\.|Am\s+(Montag|Dienstag|Mittwoch|Donnerstag|Freitag|Samstag|Sonntag)|On\s+(Mon|Tue|Wed|Thu|Fri|Sat|Sun|Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec|\d{1,4}))",
        RegexOptions.IgnoreCase | RegexOptions.Compiled);

    private static readonly Regex GreetingLineRegex = new(
        @"^(Mit\s+(freundlichen|besten|herzlichen)\s+Grüßen|Freundliche\s+Grüße|Viele\s+Grüße|Beste\s+Grüße|Herzliche\s+Grüße|Schöne\s+Grüße|Liebe\s+Grüße|Mit\s+freundlichem\s+Gruß|Best\s+regards|Kind\s+regards|Warm\s+regards|Many\s+thanks|MfG|VG|LG)\b[^.]*$",
        RegexOptions.IgnoreCase | RegexOptions.Compiled);

    private static readonly Regex RolePrefixOnlyRegex = new(
        @"^(i\.\s*A\.|i\.\s*V\.|im\s+Auftrag|in\s+Vertretung|ppa\.)$",
        RegexOptions.IgnoreCase | RegexOptions.Compiled);

    private static readonly Regex ExchangeHexPrefixRegex = new(
        @"^[0-9a-fA-F]{16,}-",
        RegexOptions.Compiled);

    private static readonly Regex WhitespaceCollapseRegex = new(
        @"\s+",
        RegexOptions.Compiled);

    public static string CleanSubject(string? subject)
    {
        if (string.IsNullOrWhiteSpace(subject))
            return string.Empty;

        string cleaned = subject.Replace('\r', ' ').Replace('\n', ' ').Trim();
        cleaned = SubjectPrefixRegex.Replace(cleaned, "");
        cleaned = WhitespaceCollapseRegex.Replace(cleaned, " ").Trim();
        return cleaned;
    }

    public static string ExtractSenderName(string? displayName, string? emailAddress, string? rawFrom)
    {
        string? candidate = CleanDisplayNameCandidate(displayName);
        if (!string.IsNullOrWhiteSpace(candidate))
            return candidate;

        if (!string.IsNullOrWhiteSpace(rawFrom) && InternetAddressList.TryParse(rawFrom, out var list))
        {
            var mb = list.Mailboxes.FirstOrDefault();
            if (mb != null)
            {
                candidate = CleanDisplayNameCandidate(mb.Name);
                if (!string.IsNullOrWhiteSpace(candidate))
                    return candidate;

                if (string.IsNullOrWhiteSpace(emailAddress))
                    emailAddress = mb.Address;
            }
        }

        // Fallback für "Name <adresse>" ohne RFC-konforme Adresse (z. B. Exchange-DN in spitzen Klammern)
        if (!string.IsNullOrWhiteSpace(rawFrom))
        {
            int ltIdx = rawFrom.IndexOf('<');
            if (ltIdx > 0)
            {
                candidate = CleanDisplayNameCandidate(rawFrom[..ltIdx]);
                if (!string.IsNullOrWhiteSpace(candidate))
                    return candidate;
            }
        }

        string? addrOrDn = !string.IsNullOrWhiteSpace(emailAddress)
            ? emailAddress
            : (!string.IsNullOrWhiteSpace(rawFrom) ? rawFrom : displayName);
        if (!string.IsNullOrWhiteSpace(addrOrDn))
        {
            string trimmed = addrOrDn.Trim().Trim('<', '>', '"', '\'');
            int atIdx = trimmed.IndexOf('@');
            if (atIdx > 0)
                return trimmed[..atIdx].Trim();

            int cnIdx = trimmed.LastIndexOf("CN=", StringComparison.OrdinalIgnoreCase);
            if (cnIdx >= 0)
            {
                string cn = trimmed[(cnIdx + 3)..].Trim();
                cn = ExchangeHexPrefixRegex.Replace(cn, "").Trim();
                if (!string.IsNullOrWhiteSpace(cn) && !string.Equals(cn, "RECIPIENTS", StringComparison.OrdinalIgnoreCase))
                    return cn;
            }

            if (!trimmed.StartsWith("/O=", StringComparison.OrdinalIgnoreCase))
                return trimmed;
        }

        return "Unbekannt";
    }

    private static string? CleanDisplayNameCandidate(string? raw)
    {
        if (string.IsNullOrWhiteSpace(raw))
            return null;

        string trimmed = raw.Trim().Trim('"', '\'', ' ');
        if (string.IsNullOrWhiteSpace(trimmed))
            return null;

        if (trimmed.StartsWith("/O=", StringComparison.OrdinalIgnoreCase))
            return null;

        if (trimmed.Contains('@') && !trimmed.Contains(' '))
        {
            int atIdx = trimmed.IndexOf('@');
            return atIdx > 0 ? trimmed[..atIdx] : null;
        }

        return WhitespaceCollapseRegex.Replace(trimmed, " ");
    }

    public static string CleanBody(string? body, bool stripQuotedHistory = true)
    {
        if (string.IsNullOrWhiteSpace(body))
            return string.Empty;

        string text = body
            .Replace("\r\n", "\n")
            .Replace('\r', '\n')
            .Replace('\u00A0', ' ')
            .Replace("\u200B", "")
            .Replace("\uFEFF", "");

        text = InlineCidRegex.Replace(text, "");
        text = SafeLinksBracketRegex.Replace(text, "");
        text = DuplicateAngleUrlRegex.Replace(text, m =>
        {
            string label = m.Groups["label"].Value.TrimEnd('/');
            string target = m.Groups["target"].Value.TrimEnd('/');
            string labelWithoutScheme = Regex.Replace(label, @"^https?://", "", RegexOptions.IgnoreCase);
            return string.Equals(labelWithoutScheme, target, StringComparison.OrdinalIgnoreCase)
                ? m.Groups["label"].Value
                : m.Value;
        });

        var rawLines = text.Split('\n');
        var keptLines = new List<string>(rawLines.Length);

        for (int i = 0; i < rawLines.Length; i++)
        {
            string line = rawLines[i];

            if (stripQuotedHistory)
            {
                if (ClassicSeparatorLineRegex.IsMatch(line) || TeamsBlockStartRegex.IsMatch(line))
                    break;

                if (HorizontalRuleRegex.IsMatch(line) && IsFollowedByQuotedOrTeamsSection(rawLines, i + 1))
                    break;

                if (IsQuotedHeaderBlockStart(rawLines, i))
                    break;

                if (WroteSingleLineRegex.IsMatch(line))
                    break;

                if (i + 1 < rawLines.Length &&
                    WroteFirstLineHintRegex.IsMatch(line) &&
                    WroteSingleLineRegex.IsMatch(line.TrimEnd() + " " + rawLines[i + 1].TrimStart()))
                {
                    break;
                }

                // Einzelne Zitatzeilen ("> ...") überspringen
                if (line.TrimStart().StartsWith('>'))
                    continue;
            }

            keptLines.Add(line.TrimEnd());
        }

        // Mehrfache Leerzeilen auf maximal eine Leerzeile glätten
        var sb = new StringBuilder();
        bool lastWasEmpty = true; // unterdrückt führende Leerzeilen
        foreach (string line in keptLines)
        {
            bool isEmpty = string.IsNullOrWhiteSpace(line);
            if (isEmpty)
            {
                if (!lastWasEmpty)
                {
                    sb.AppendLine();
                    lastWasEmpty = true;
                }
            }
            else
            {
                sb.AppendLine(line);
                lastWasEmpty = false;
            }
        }

        return sb.ToString().TrimEnd();
    }

    private static bool IsFollowedByQuotedOrTeamsSection(string[] lines, int startIndex)
    {
        int inspected = 0;
        for (int j = startIndex; j < lines.Length && inspected < 5; j++)
        {
            if (string.IsNullOrWhiteSpace(lines[j]))
                continue;

            inspected++;
            if (IsQuotedHeaderBlockStart(lines, j) ||
                TeamsBlockStartRegex.IsMatch(lines[j]) ||
                ClassicSeparatorLineRegex.IsMatch(lines[j]))
            {
                return true;
            }
        }

        return false;
    }

    private static bool IsQuotedHeaderBlockStart(string[] lines, int index)
    {
        if (!QuoteHeaderStartRegex.IsMatch(lines[index]))
            return false;

        int headerMatches = 0;
        int maxLookahead = Math.Min(lines.Length, index + 7);
        for (int j = index + 1; j < maxLookahead; j++)
        {
            string next = lines[j];
            if (string.IsNullOrWhiteSpace(next))
            {
                if (headerMatches >= 2)
                    return true;
                continue;
            }

            if (QuoteHeaderFollowLineRegex.IsMatch(next))
            {
                headerMatches++;
                if (headerMatches >= 2)
                    return true;
            }
        }

        return headerMatches >= 2;
    }

    public static SignatureSplitResult SplitSignature(string cleanedBody)
    {
        if (string.IsNullOrWhiteSpace(cleanedBody))
            return new SignatureSplitResult();

        var lines = cleanedBody.Replace("\r\n", "\n").Split('\n');
        int searchStart = Math.Max(0, lines.Length - 26);

        // 1. Expliziten Signaturtrenner ("--", "---") im unteren Bereich prüfen
        int dashIndex = -1;
        for (int i = searchStart; i < lines.Length; i++)
        {
            string t = lines[i].Trim();
            if (t == "--" || t == "---" || t == "—")
            {
                dashIndex = i;
                break;
            }
        }

        // 2. Grußformel im unteren Bereich suchen
        int greetingSearchEnd = dashIndex >= 0 ? dashIndex : lines.Length;
        int greetingSearchStart = Math.Max(0, greetingSearchEnd - 22);
        int greetingIndex = -1;
        for (int i = greetingSearchStart; i < greetingSearchEnd; i++)
        {
            string t = lines[i].Trim();
            if (t.Length > 0 && t.Length <= 50 && GreetingLineRegex.IsMatch(t))
                greetingIndex = i;
        }

        if (dashIndex >= 0)
        {
            string bodyWithoutFooter = JoinTrimmedLines(lines, 0, dashIndex);
            string substantive = greetingIndex >= 0
                ? JoinTrimmedLines(lines, 0, greetingIndex)
                : bodyWithoutFooter;
            string footer = JoinTrimmedLines(lines, dashIndex + 1, lines.Length);

            return new SignatureSplitResult
            {
                FullBody = cleanedBody,
                BodyWithoutSignatureFooter = bodyWithoutFooter,
                SubstantiveBody = substantive,
                SignatureFooter = CountNonEmptyLines(footer) >= 1 ? footer : ""
            };
        }

        if (greetingIndex >= 0)
        {
            string substantive = JoinTrimmedLines(lines, 0, greetingIndex);

            // Persönliche Grußformel + Name (ggf. "i. A." + Name) beibehalten
            int cursor = greetingIndex + 1;
            while (cursor < lines.Length && string.IsNullOrWhiteSpace(lines[cursor]))
                cursor++;

            if (cursor < lines.Length)
            {
                if (RolePrefixOnlyRegex.IsMatch(lines[cursor].Trim()))
                {
                    cursor++;
                    while (cursor < lines.Length && string.IsNullOrWhiteSpace(lines[cursor]))
                        cursor++;
                }

                if (cursor < lines.Length)
                    cursor++; // Namenszeile einschließen
            }

            string bodyWithGreetingAndName = JoinTrimmedLines(lines, 0, cursor);
            string footer = JoinTrimmedLines(lines, cursor, lines.Length);

            // Erst ab >= 2 nicht-leeren Zeilen unterhalb des Namens als Firmen-/Signaturblock werten
            if (CountNonEmptyLines(footer) >= 2)
            {
                return new SignatureSplitResult
                {
                    FullBody = cleanedBody,
                    BodyWithoutSignatureFooter = bodyWithGreetingAndName,
                    SubstantiveBody = substantive,
                    SignatureFooter = footer
                };
            }

            return new SignatureSplitResult
            {
                FullBody = cleanedBody,
                BodyWithoutSignatureFooter = cleanedBody,
                SubstantiveBody = substantive,
                SignatureFooter = ""
            };
        }

        return new SignatureSplitResult
        {
            FullBody = cleanedBody,
            BodyWithoutSignatureFooter = cleanedBody,
            SubstantiveBody = cleanedBody,
            SignatureFooter = ""
        };
    }

    /// <summary>
    /// Wählt aus den chronologisch absteigend sortierten Kandidaten die zielführenden Mails für
    /// "Auswahl_meinGPT" aus und dedupliziert optional wiederholte Firmen-Signaturblöcke ab Mail 2.
    /// </summary>
    public static List<PreparedMailCandidate> SelectForMeinGpt(
        IList<PreparedMailCandidate> candidatesNewestFirst,
        int minBodyChars,
        int maxSelectedMails,
        bool deduplicateSignatures)
    {
        var seenBodies = new HashSet<string>(StringComparer.Ordinal);
        var seenTopics = new HashSet<string>(StringComparer.Ordinal);
        var passed = new List<PreparedMailCandidate>();

        foreach (var c in candidatesNewestFirst)
        {
            c.BodyForSelection = c.CleanBody;

            if (c.SubstantiveBody.Trim().Length < minBodyChars)
            {
                c.ExclusionReason = MailExclusionReason.TooShort;
                continue;
            }

            string normalizedBody = NormalizeComparisonKey(c.SubstantiveBody);
            if (!seenBodies.Add(normalizedBody))
            {
                c.ExclusionReason = MailExclusionReason.DuplicateBody;
                continue;
            }

            string topicKey = NormalizeComparisonKey(c.CleanSubject);
            if (!string.IsNullOrEmpty(topicKey) && !seenTopics.Add(topicKey))
            {
                c.ExclusionReason = MailExclusionReason.SameTopic;
                continue;
            }

            passed.Add(c);
        }

        List<PreparedMailCandidate> selected;
        if (maxSelectedMails > 0 && passed.Count > maxSelectedMails)
        {
            selected = SelectBalancedMix(passed, maxSelectedMails);
            var selectedSet = new HashSet<PreparedMailCandidate>(selected);
            foreach (var c in passed)
            {
                if (!selectedSet.Contains(c))
                    c.ExclusionReason = MailExclusionReason.OverLimit;
            }
        }
        else
        {
            selected = passed;
        }

        if (deduplicateSignatures && selected.Count > 1)
        {
            var seenSignatureFooters = new HashSet<string>(StringComparer.Ordinal);
            foreach (var item in selected)
            {
                if (string.IsNullOrWhiteSpace(item.SignatureFooter))
                    continue;

                string footerKey = NormalizeComparisonKey(item.SignatureFooter);
                if (!seenSignatureFooters.Add(footerKey))
                {
                    var split = SplitSignature(item.CleanBody);
                    if (!string.IsNullOrWhiteSpace(split.BodyWithoutSignatureFooter))
                        item.BodyForSelection = split.BodyWithoutSignatureFooter;
                }
            }
        }

        return selected;
    }

    private static List<PreparedMailCandidate> SelectBalancedMix(List<PreparedMailCandidate> newestFirst, int limit)
    {
        // Drei Längen-Körbe (kurz < 250, mittel 250..800, ausführlich > 800 Zeichen), jeweils neueste zuerst
        var shortBucket = new Queue<PreparedMailCandidate>(newestFirst.Where(c => c.SubstantiveBody.Length < 250));
        var mediumBucket = new Queue<PreparedMailCandidate>(newestFirst.Where(c => c.SubstantiveBody.Length is >= 250 and <= 800));
        var longBucket = new Queue<PreparedMailCandidate>(newestFirst.Where(c => c.SubstantiveBody.Length > 800));

        var picked = new HashSet<PreparedMailCandidate>();
        var buckets = new[] { shortBucket, mediumBucket, longBucket };

        while (picked.Count < limit && buckets.Any(b => b.Count > 0))
        {
            foreach (var bucket in buckets)
            {
                if (picked.Count >= limit)
                    break;
                if (bucket.Count > 0)
                    picked.Add(bucket.Dequeue());
            }
        }

        // Reihenfolge neueste zuerst beibehalten
        return newestFirst.Where(picked.Contains).ToList();
    }

    private static string NormalizeComparisonKey(string? text)
    {
        if (string.IsNullOrWhiteSpace(text))
            return string.Empty;

        return WhitespaceCollapseRegex.Replace(text.Trim().ToLowerInvariant(), " ");
    }

    private static string JoinTrimmedLines(string[] lines, int start, int endExclusive)
    {
        if (start >= endExclusive)
            return string.Empty;

        int s = start;
        int e = endExclusive - 1;
        while (s <= e && string.IsNullOrWhiteSpace(lines[s]))
            s++;
        while (e >= s && string.IsNullOrWhiteSpace(lines[e]))
            e--;

        if (s > e)
            return string.Empty;

        var sb = new StringBuilder();
        for (int i = s; i <= e; i++)
        {
            sb.Append(lines[i]);
            if (i < e)
                sb.Append(Environment.NewLine);
        }

        return sb.ToString();
    }

    private static int CountNonEmptyLines(string text)
    {
        if (string.IsNullOrWhiteSpace(text))
            return 0;

        int count = 0;
        foreach (var line in text.Replace("\r\n", "\n").Split('\n'))
        {
            if (!string.IsNullOrWhiteSpace(line))
                count++;
        }

        return count;
    }
}
