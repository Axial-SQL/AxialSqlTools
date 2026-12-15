using System;
using System.Linq;

namespace AxialSqlTools
{
    internal static class RecipientTests
    {
        public static void Run()
        {
            if (EmailAddresses.SingleMailbox("DBA <dba@example.net>") != "dba@example.net" ||
                EmailAddresses.SingleMailbox("bad") != null ||
                EmailAddresses.SingleMailbox("a@example.net;b@example.net") != null)
                throw new Exception("Cc myself needs exactly one valid address.");
            var to = EmailAddresses.Parse("dba@example.net");
            var cc = EmailAddresses.Parse("DBA@example.net;owner@example.net");
            var bcc = EmailAddresses.Parse("owner@example.net;private@example.net");
            EmailAddresses.Deduplicate(to, cc, bcc);
            if (to.Single() != "dba@example.net" || cc.Single() != "owner@example.net" || bcc.Single() != "private@example.net")
                throw new Exception("Duplicate delivery across recipient fields.");

            Expect(null);
            Expect("  ; , \r\n ");
            Expect(" team@example.com; jane@example.com,TEAM@example.com; ",
                "team@example.com", "jane@example.com");
            Expect("one@example.net two@example.net\r\nthree@example.net\tfour@example.net",
                "one@example.net", "two@example.net", "three@example.net", "four@example.net");
            Expect("\"Doe, Jane\" <jane@example.com>, DBA Team <team+oncall@example.com>",
                "jane@example.com", "team+oncall@example.com");
            Expect("Jane Doe <jane@example.com>;JANE@example.com", "jane@example.com");
            Reject("ok@example.com;invalid");
            Reject("bad@");
            Reject("name@example..com");
            Reject("bad..name@example.com");
            Reject("team@example.com\r\nBcc: other@example.com");
            Reject("first@example.com <second@example.com>");
            Reject("\"a;b\"@example.net");
            Reject("user@example.net, other@@example.com");
        }

        private static void Expect(string text, params string[] expected)
        {
            if (!EmailAddresses.Parse(text).SequenceEqual(expected))
                throw new Exception("Incorrect parsed recipients for " + text);
        }

        private static void Reject(string text)
        {
            try
            {
                EmailAddresses.Parse(text);
            }
            catch (FormatException)
            {
                return;
            }
            throw new Exception("Invalid recipient accepted for " + text);
        }
    }
}
