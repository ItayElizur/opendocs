using System;
using System.IO;
using Microsoft.Win32;
using OfficeAi.Shared;

namespace OutlookAiAddIn
{
    public static partial class OutlookTools
    {
        // The signature the user set as Outlook's default (new messages, or replies/forwards), as an HTML fragment,
        // or "" when none is set or it can't be read. Never throws: a draft without the signature beats no draft.
        // The pure parts are in OfficeAi.Shared.MailSignature. See OutlookTools.Signature.cs.md.
        private static string UserSignatureHtml(bool reply)
        {
            try
            {
                string name = DefaultSignatureName(reply);
                DebugLog.Write("UserSignatureHtml(reply=" + reply + "): default signature name " + (name ?? "(none found)"));
                if (name == null) return "";
                string dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "Microsoft", "Signatures");
                string file = Path.Combine(dir, name + ".htm");
                if (!File.Exists(file)) return "";
                return MailSignature.Fragment(MailSignature.Decode(File.ReadAllBytes(file)), dir);
            }
            catch (Exception ex)
            {
                DebugLog.WriteException("UserSignatureHtml", ex);
                return "";
            }
        }

        private static string UserSignatureText(bool reply) => MailSignature.ToText(UserSignatureHtml(reply));

        // The account's own setting wins (an explicit empty value means "none"); the global mail setting is the fallback.
        private static string DefaultSignatureName(bool reply)
        {
            string accountValue = reply ? "Reply-Forward Signature" : "New Signature";
            string global = reply ? "ReplySignature" : "NewSignature";
            string me = "";
            try { me = SmtpOf(Ns.CurrentUser.AddressEntry) ?? ""; } catch { }
            if (me.Length > 0)
            {
                using (RegistryKey accounts = Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Office\16.0\Outlook\Profiles\" + Ns.CurrentProfileName + @"\9375CFF0413111d3B88A00104B2A6676"))
                {
                    if (accounts != null)
                        foreach (string n in accounts.GetSubKeyNames())
                            using (RegistryKey k = accounts.OpenSubKey(n))
                            {
                                if (k == null || !string.Equals(MailSignature.NameFromRegistry(k.GetValue("Email")), me, StringComparison.OrdinalIgnoreCase)) continue;
                                object v = k.GetValue(accountValue);
                                if (v != null) return MailSignature.NameFromRegistry(v);
                            }
                }
            }
            using (RegistryKey k = Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Office\16.0\Common\MailSettings"))
                return k == null ? null : MailSignature.NameFromRegistry(k.GetValue(global));
        }
    }
}
