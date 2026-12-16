using System;
using System.Collections.Generic;
using System.Linq;
using System.Net.Mail;

namespace AxialSqlTools
{
    internal static class EmailAddresses
    {
        internal static string SingleMailbox(string input)
        {
            try
            {
                var addresses = Parse(input);
                return addresses.Count == 1 ? addresses[0] : null;
            }
            catch (FormatException)
            {
                return null;
            }
        }

        internal static void Deduplicate(List<string> to, List<string> cc, List<string> bcc)
        {
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            to.RemoveAll(address => !seen.Add(address));
            cc.RemoveAll(address => !seen.Add(address));
            bcc.RemoveAll(address => !seen.Add(address));
        }

        // Both SMTP and Database Mail must receive the exact addresses displayed on the chips.
        public static List<string> Parse(string input)
        {
            var result = new List<string>();
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var value in Split(input ?? string.Empty))
            {
                var mailbox = new MailAddress(value);
                var address = mailbox.Address;

                // MailAddress can treat malformed leading text as a display name. Only allow
                // explicit Name <address> syntax, and never pass list separators to Database Mail.
                bool bare = value.Equals(address, StringComparison.OrdinalIgnoreCase);
                bool named = value.EndsWith("<" + address + ">", StringComparison.OrdinalIgnoreCase)
                    && !mailbox.DisplayName.Contains("@");
                if ((!bare && !named) || address.Any(c => char.IsControl(c) || c == ';' || c == ',') ||
                    address.StartsWith(".", StringComparison.Ordinal) || address.Contains("..") ||
                    address.Contains(".@") || address.Contains("@.") || address.EndsWith(".", StringComparison.Ordinal))
                    throw new FormatException("Invalid recipient address.");

                if (seen.Add(address))
                    result.Add(address);
            }
            return result;
        }

        // Preserve commas in quoted Outlook display names. Plain addresses can also
        // be separated by whitespace, including rows pasted from a results grid.
        private static IEnumerable<string> Split(string text)
        {
            int start = 0;
            bool quoted = false;
            for (int i = 0; i <= text.Length; i++)
            {
                if (i < text.Length)
                {
                    char c = text[i];
                    if (c == '"' && (i == 0 || text[i - 1] != '\\'))
                        quoted = !quoted;
                    if (c != ';' && c != '\r' && c != '\n' && c != '\t' && (c != ',' || quoted))
                        continue;
                }

                string part = text.Substring(start, i - start).Trim();
                start = i + 1;
                if (part.Contains("<"))
                    yield return part;
                else
                    foreach (var address in part.Split((char[])null, StringSplitOptions.RemoveEmptyEntries))
                        yield return address;
            }
        }
    }
}
