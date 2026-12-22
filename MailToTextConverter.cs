using System;
using System.IO;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using MimeKit;
using MimeKit.Text;

public class MailContent
{
    public string Subject { get; set; } = "";
    public DateTimeOffset? Date { get; set; }
    public string From { get; set; } = "";
    public string SenderName { get; set; } = "";
    public string To { get; set; } = "";
    public string Cc { get; set; } = "";
    public string Body { get; set; } = "";
}

public static class MailToTextConverter
{
    private static readonly byte[] OleSignature = { 0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1 };

    // Alte Mails ohne Charset-Angabe sind meist Windows-1252
    private static readonly ParserOptions LegacyParserOptions = CreateLegacyParserOptions();

    private static ParserOptions CreateLegacyParserOptions()
    {
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
        return new ParserOptions { CharsetEncoding = Encoding.GetEncoding(1252) };
    }

    public static MailContent Read(string path)
    {
        if (string.Equals(Path.GetExtension(path), ".mim", StringComparison.OrdinalIgnoreCase))
            return ReadMim(path);

        return IsMsg(path) ? ReadMsg(path) : ReadEml(path);
    }

    public static void WriteText(string sourceMail, string targetTxt, bool utf8Bom, bool stripQuotedHistory = true)
    {
        var content = Read(sourceMail);
        File.WriteAllText(targetTxt, Format(content, stripQuotedHistory), new UTF8Encoding(utf8Bom));
    }

    /// <summary>
    /// Formatiert eine E-Mail für den meinGPT-Stil-Skill:
    /// Nur bereinigter Betreff und bereinigter Textkörper (keine fremden Empfängeradressen).
    /// </summary>
    public static string Format(MailContent mail, bool stripQuotedHistory = true)
    {
        string cleanSubject = MailStyleCleaner.CleanSubject(mail.Subject);
        string cleanBody = MailStyleCleaner.CleanBody(mail.Body, stripQuotedHistory);
        return FormatPrepared(cleanSubject, cleanBody);
    }

    public static string FormatPrepared(string cleanSubject, string preparedBody)
    {
        var sb = new StringBuilder();
        sb.Append("Betreff: ").AppendLine(string.IsNullOrWhiteSpace(cleanSubject) ? "(Kein Betreff)" : cleanSubject);
        sb.AppendLine();
        if (!string.IsNullOrWhiteSpace(preparedBody))
            sb.AppendLine(preparedBody.TrimEnd());
        return sb.ToString();
    }

    private static bool IsMsg(string path)
    {
        if (string.Equals(Path.GetExtension(path), ".msg", StringComparison.OrdinalIgnoreCase))
            return true;

        // Dateiendung kann fehlen oder falsch sein: OLE-Signatur prüfen
        var header = new byte[OleSignature.Length];
        using var fs = File.OpenRead(path);
        int read = fs.Read(header, 0, header.Length);
        return read == header.Length && header.SequenceEqual(OleSignature);
    }

    // .mim = altes OS.5|ECM-Containerformat: MIME-Hülle mit der eigentlichen Mail (RFC 822) als MessagePart oder Base64-MimePart
    private static MailContent ReadMim(string path)
    {
        using var outer = MimeMessage.Load(LegacyParserOptions, path);

        var messagePart = outer.BodyParts.OfType<MessagePart>().FirstOrDefault();
        if (messagePart?.Message != null)
            return ToContent(messagePart.Message);

        var mimePart = outer.BodyParts.OfType<MimePart>().FirstOrDefault(p => p.Content != null)
            ?? throw new InvalidDataException("Die .mim-Datei enthält keine eingebettete Mail.");

        using var ms = new MemoryStream();
        mimePart.Content!.DecodeTo(ms);
        ms.Position = 0;

        using var inner = MimeMessage.Load(LegacyParserOptions, ms);
        return ToContent(inner);
    }

    private static MailContent ReadEml(string path)
    {
        using var message = MimeMessage.Load(LegacyParserOptions, path);
        return ToContent(message);
    }

    private static MailContent ToContent(MimeMessage message)
    {
        string body = message.TextBody ?? "";
        if (string.IsNullOrWhiteSpace(body) && !string.IsNullOrWhiteSpace(message.HtmlBody))
            body = new HtmlToText().Convert(message.HtmlBody);

        var firstSender = message.From.Mailboxes.FirstOrDefault() ?? message.Sender;
        string rawFrom = FormatAddresses(message.From);
        string senderName = MailStyleCleaner.ExtractSenderName(firstSender?.Name, firstSender?.Address, rawFrom);

        return new MailContent
        {
            Subject = message.Subject ?? "",
            Date = message.Date == DateTimeOffset.MinValue ? null : message.Date.ToLocalTime(),
            From = rawFrom,
            SenderName = senderName,
            To = FormatAddresses(message.To),
            Cc = FormatAddresses(message.Cc),
            Body = body
        };
    }

    private static MailContent ReadMsg(string path)
    {
        using var msg = new MsgReader.Outlook.Storage.Message(path);

        string body = msg.BodyText ?? "";
        if (string.IsNullOrWhiteSpace(body) && !string.IsNullOrWhiteSpace(msg.BodyHtml))
            body = new HtmlToText().Convert(msg.BodyHtml);
        if (string.IsNullOrWhiteSpace(body) && !string.IsNullOrWhiteSpace(msg.BodyRtf))
            body = ConvertRtfToPlainText(msg.BodyRtf);

        string rawFrom = msg.GetEmailSender(false, false) ?? "";
        string senderName = MailStyleCleaner.ExtractSenderName(msg.Sender?.DisplayName, msg.Sender?.Email, rawFrom);
        DateTimeOffset? rawDate = msg.SentOn ?? msg.ReceivedOn;

        return new MailContent
        {
            Subject = msg.Subject ?? "",
            Date = rawDate?.ToLocalTime(),
            From = rawFrom,
            SenderName = senderName,
            To = msg.GetEmailRecipients(MsgReader.Outlook.RecipientType.To, false, false) ?? "",
            Cc = msg.GetEmailRecipients(MsgReader.Outlook.RecipientType.Cc, false, false) ?? "",
            Body = body
        };
    }

    private static string ConvertRtfToPlainText(string rtf)
    {
        try
        {
            using var rtb = new RichTextBox();
            rtb.Rtf = rtf;
            return rtb.Text ?? "";
        }
        catch
        {
            return "";
        }
    }

    private static string FormatAddresses(InternetAddressList list)
    {
        return string.Join("; ", list.Mailboxes.Select(m =>
            string.IsNullOrWhiteSpace(m.Name) ? m.Address : $"{m.Name} <{m.Address}>"));
    }
}
