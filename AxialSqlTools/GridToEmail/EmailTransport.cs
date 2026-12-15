using Microsoft.Data.SqlClient;
using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using System.Net;
using System.Net.Mail;
using System.Text;
using System.Threading;
using System.Threading.Tasks;

namespace AxialSqlTools
{
    internal sealed class EmailSender
    {
        private readonly MailAddress from;
        private readonly SettingsManager.SmtpSettings smtpSettings;
        private readonly string connectionString;
        private readonly string profile;

        public string DisplayName { get; }

        private EmailSender(MailAddress address, SettingsManager.SmtpSettings settings)
        {
            from = address;
            smtpSettings = settings;
            DisplayName = address.Address + " (SMTP)";
        }

        private EmailSender(string connectionString, string profile)
        {
            this.connectionString = connectionString;
            this.profile = profile;
            DisplayName = profile + " (Database Mail)";
        }

        public override string ToString() => DisplayName;

        public static EmailSender ForSmtp(string address, SettingsManager.SmtpSettings settings)
        {
            if (string.IsNullOrWhiteSpace(address) || settings == null ||
                string.IsNullOrWhiteSpace(settings.ServerName) || settings.Port < 1 || settings.Port > 65535)
                return null;

            try
            {
                return new EmailSender(new MailAddress(address.Trim()), settings);
            }
            catch (FormatException)
            {
                return null;
            }
        }

        public static async Task<List<EmailSender>> LoadProfilesAsync(string connectionString, CancellationToken token)
        {
            // A profile can fail over between accounts. Pick the profile, not an individual relay.
            var profiles = new SortedSet<string>(StringComparer.OrdinalIgnoreCase);
            if (!string.IsNullOrWhiteSpace(connectionString))
            {
                using (var connection = new SqlConnection(connectionString))
                using (var command = new SqlCommand("msdb.dbo.sysmail_help_profile_sp", connection))
                {
                    command.CommandType = CommandType.StoredProcedure;
                    await connection.OpenAsync(token).ConfigureAwait(false);
                    using (var reader = await command.ExecuteReaderAsync(token).ConfigureAwait(false))
                    {
                        int name = reader.GetOrdinal("name");
                        while (await reader.ReadAsync(token).ConfigureAwait(false))
                            profiles.Add(reader.GetString(name));
                    }
                }
            }

            return profiles.Select(name => new EmailSender(connectionString, name)).ToList();
        }

        public Task<string> SendAsync(List<string> to, List<string> cc, List<string> bcc,
            string subject, string html, string attachmentPath, CancellationToken token)
        {
            // Opening the local file and starting an SMTP request can block before the first await.
            return Task.Run(async () =>
            {
                using (var message = new MailMessage())
                {
                    PrepareMessage(message, to, cc, bcc, subject, html, attachmentPath);
                    return smtpSettings != null
                        ? await SendSmtpAsync(message, token).ConfigureAwait(false)
                        : await QueueDatabaseMailAsync(message, token).ConfigureAwait(false);
                }
            }, token);
        }

        internal static void PrepareMessage(MailMessage message, List<string> to, List<string> cc, List<string> bcc,
            string subject, string html, string attachmentPath)
        {
            if (to == null || to.Count == 0)
                throw new ArgumentException("Add at least one To recipient.");
            if (string.IsNullOrWhiteSpace(subject) || subject.Contains("\r") || subject.Contains("\n"))
                throw new ArgumentException("Enter a single-line subject.");

            foreach (string address in to)
                message.To.Add(new MailAddress(address));
            foreach (string address in cc)
                message.CC.Add(new MailAddress(address));
            foreach (string address in bcc)
                message.Bcc.Add(new MailAddress(address));

            message.SubjectEncoding = Encoding.UTF8;
            message.Subject = subject;
            message.IsBodyHtml = true;
            message.BodyEncoding = Encoding.UTF8;
            message.Body = html;
            if (!string.IsNullOrEmpty(attachmentPath))
                message.Attachments.Add(new Attachment(attachmentPath));
        }

        private async Task<string> SendSmtpAsync(MailMessage message, CancellationToken token)
        {
            message.From = from;
            using (var client = new SmtpClient(smtpSettings.ServerName.Trim(), smtpSettings.Port))
            using (var timeout = CancellationTokenSource.CreateLinkedTokenSource(token))
            {
                client.EnableSsl = smtpSettings.EnableSsl;
                client.DeliveryMethod = SmtpDeliveryMethod.Network;
                client.UseDefaultCredentials = false;
                if (!string.IsNullOrWhiteSpace(smtpSettings.Username))
                    client.Credentials = new NetworkCredential(smtpSettings.Username, smtpSettings.Password);

                // SmtpClient.Timeout only applies to synchronous sends on .NET Framework.
                token.ThrowIfCancellationRequested();
                timeout.CancelAfter(TimeSpan.FromMinutes(2));
                try
                {
                    Task pending = client.SendMailAsync(message);
                    using (timeout.Token.Register(client.SendAsyncCancel))
                        await pending.ConfigureAwait(false);
                }
                catch (OperationCanceledException) when (!token.IsCancellationRequested && timeout.IsCancellationRequested)
                {
                    throw new TimeoutException("SMTP timed out. Check the delivery status before retrying.");
                }
                catch (SmtpFailedRecipientException ex)
                {
                    throw new InvalidOperationException("SMTP rejected at least one recipient. Other recipients may have received the message.", ex);
                }
            }
            return "Message accepted by the SMTP server.";
        }

        private async Task<string> QueueDatabaseMailAsync(MailMessage message, CancellationToken token)
        {
            using (var connection = new SqlConnection(connectionString))
            using (var command = connection.CreateCommand())
            {
                ConfigureDatabaseMail(command, profile, message);
                await connection.OpenAsync(token).ConfigureAwait(false);
                await command.ExecuteNonQueryAsync(token).ConfigureAwait(false);
                if (!(command.Parameters["@MailItemId"].Value is int id) || id < 1)
                    throw new InvalidOperationException("Database Mail did not confirm a queue ID. Check the queue before retrying.");
                return $"Queued in Database Mail (ID {id}).";
            }
        }

        internal static void ConfigureDatabaseMail(SqlCommand command, string profile, MailMessage message)
        {
            const string queue = @"
                DECLARE @rc int;
                EXEC @rc = msdb.dbo.sp_send_dbmail
                    @profile_name = @Profile,
                    @recipients = @Recipients,
                    @copy_recipients = @Cc,
                    @blind_copy_recipients = @Bcc,
                    @subject = @Subject,
                    @body = @Body,
                    @body_format = 'HTML',
                    @mailitem_id = @MailItemId OUTPUT;
                IF @rc <> 0 OR @MailItemId IS NULL
                    THROW 50001, 'Database Mail did not queue the message.', 1;";

            if (message.Subject.Length > 255)
                throw new ArgumentException("Database Mail subjects cannot exceed 255 characters.");

            command.Parameters.Add("@Profile", SqlDbType.NVarChar, 128).Value = profile;
            command.Parameters.Add("@Recipients", SqlDbType.VarChar, -1).Value = Addresses(message.To);
            command.Parameters.Add("@Cc", SqlDbType.VarChar, -1).Value = Addresses(message.CC);
            command.Parameters.Add("@Bcc", SqlDbType.VarChar, -1).Value = Addresses(message.Bcc);
            command.Parameters.Add("@Subject", SqlDbType.NVarChar, 255).Value = message.Subject;
            command.Parameters.Add("@Body", SqlDbType.NVarChar, -1).Value = message.Body;
            command.Parameters.Add("@MailItemId", SqlDbType.Int).Direction = ParameterDirection.Output;
            command.CommandText = queue;

            if (message.Attachments.Count == 0)
                return;

            // @file_attachments resolves paths on the SQL host. Keep the existing local-file
            // upload atomic with enqueue so a failed insert cannot leave mail without its file.
            var file = message.Attachments[0];
            command.Parameters.Add("@FileName", SqlDbType.NVarChar, 260).Value = file.Name;
            command.Parameters.Add("@FileSize", SqlDbType.Int).Value = checked((int)file.ContentStream.Length);
            command.Parameters.Add("@Content", SqlDbType.VarBinary, -1).Value = file.ContentStream;
            command.CommandText = @"
                SET XACT_ABORT ON;
                BEGIN TRY
                    BEGIN TRANSACTION;
                    " + queue + @"
                    INSERT INTO msdb.dbo.sysmail_attachments (mailitem_id, filename, filesize, attachment)
                    VALUES (@MailItemId, @FileName, @FileSize, @Content);
                    COMMIT TRANSACTION;
                END TRY
                BEGIN CATCH
                    IF XACT_STATE() <> 0 ROLLBACK TRANSACTION;
                    THROW;
                END CATCH;";
        }

        private static object Addresses(MailAddressCollection addresses)
        {
            if (addresses.Count == 0)
                return DBNull.Value;

            // Database Mail accepts a delimited varchar list and cannot preserve arbitrary
            // quoted delimiters or Unicode mailboxes. Avoid silently changing recipients.
            if (addresses.Any(a => a.Address.Any(c => c == ';' || c == ',' || c > 127)))
                throw new ArgumentException("Use plain ASCII email addresses without commas or semicolons for Database Mail.");

            return string.Join(";", addresses.Select(a => a.Address));
        }
    }
}
