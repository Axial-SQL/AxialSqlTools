using Microsoft.Data.SqlClient;
using System;
using System.Collections.Generic;
using System.Data;
using System.IO;
using System.Net.Mail;
using System.Threading;

namespace AxialSqlTools
{
    // Exercise the envelope and SQL parameters without connecting to a mail server.
    internal static class TransportTests
    {
        public static void Run()
        {
            var settings = new SettingsManager.SmtpSettings();
            const string address = "sender@example.com";
            Require(EmailSender.ForSmtp(address, settings) == null, "Missing SMTP host");
            settings.ServerName = "smtp.example.com";
            Require(EmailSender.ForSmtp("invalid", settings) == null, "Invalid SMTP address");
            var sender = EmailSender.ForSmtp(address, settings);
            Require(sender.DisplayName == address + " (SMTP)", "SMTP name");
            var to = new List<string> { "one@example.com", "two@example.com" };
            var cc = new List<string> { "copy@example.com" };
            var bcc = new List<string> { "hidden@example.com" };
            var empty = new List<string>();
            var cancelled = new CancellationToken(true);
            Require(sender.SendAsync(to, cc, bcc, "Brief", "Body", null, cancelled).IsCanceled, "Cancelled before send");

            const string subject = "Alex's report";
            const string html = "<p>Report &amp; résumé</p>";
            using (var message = new MailMessage())
            using (var command = new SqlCommand())
            {
                EmailSender.PrepareMessage(message, to, cc, bcc, subject, html, null);
                Require(message.IsBodyHtml && message.Body == html && message.Attachments.Count == 0, "Inline body");
                Require(message.To.Count == 2 && message.CC[0].Address == cc[0] && message.Bcc[0].Address == bcc[0], "SMTP recipients");
                EmailSender.ConfigureDatabaseMail(command, "DBA's mail", message);
                Require(!command.CommandText.Contains("sysmail_attachments") && !command.Parameters.Contains("@Content"), "Inline SQL permissions");
                Require((string)command.Parameters["@Recipients"].Value == string.Join(";", to), "SQL To");
                Require((string)command.Parameters["@Cc"].Value == cc[0] && (string)command.Parameters["@Bcc"].Value == bcc[0], "SQL Cc and Bcc");
                Require((string)command.Parameters["@Body"].Value == html && (string)command.Parameters["@Subject"].Value == subject, "SQL content");
                Require(!command.CommandText.Contains(subject) && !command.CommandText.Contains(bcc[0]), "SQL parameters");
                Require(command.Parameters["@MailItemId"].Direction == ParameterDirection.Output, "Database Mail queue confirmation");
            }

            var path = Path.GetTempFileName();
            try
            {
                File.WriteAllBytes(path, new byte[] { 1, 2, 3 });
                using (var message = new MailMessage())
                using (var command = new SqlCommand())
                {
                    EmailSender.PrepareMessage(message, to, empty, empty, subject, html, path);
                    EmailSender.ConfigureDatabaseMail(command, "DBA", message);
                    Require(command.Parameters["@Cc"].Value == DBNull.Value && command.Parameters["@Bcc"].Value == DBNull.Value, "Empty recipients");
                    Require((string)command.Parameters["@FileName"].Value == Path.GetFileName(path), "No local path in mail");
                    Require((int)command.Parameters["@FileSize"].Value == 3 && ((Stream)command.Parameters["@Content"].Value).ReadByte() == 1, "Attachment stream");
                    Require(command.CommandText.Contains("ROLLBACK TRANSACTION") && command.CommandText.Contains("COMMIT TRANSACTION"), "Atomic enqueue");
                }
            }
            finally
            {
                File.Delete(path);
            }
        }

        private static void Require(bool value, string name)
        {
            if (!value) throw new InvalidOperationException(name);
        }
    }
}
