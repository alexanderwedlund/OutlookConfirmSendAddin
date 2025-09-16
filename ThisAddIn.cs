using System;
using System.Collections.Generic;
using System.Text;
using System.Windows.Forms;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace OutlookConfirmSendAddin
{
    public partial class ThisAddIn
    {
        private void ThisAddIn_Startup(object sender, System.EventArgs e)
        {
            this.Application.ItemSend += Application_ItemSend;
        }
        private void Application_ItemSend(object Item, ref bool Cancel)
        {
            try
            {
                if (Item is Outlook.MailItem mail)
                {
                    string senderDomain = GetDomain(mail.SendUsingAccount?.SmtpAddress);
                    if (string.IsNullOrEmpty(senderDomain))
                        senderDomain = GetDomain(GetCurrentUserPrimarySmtp());
                    var lines = new List<string>();
                    foreach (Outlook.Recipient r in mail.Recipients)
                    {
                        string addr = GetRecipientSmtpBestEffort(r);
                        string shown = string.IsNullOrWhiteSpace(addr) ? (r.Name ?? "(okänd)") : addr;
                        string rDomain = GetDomain(addr);
                        bool isInternal = !string.IsNullOrEmpty(senderDomain)
                                       && !string.IsNullOrEmpty(rDomain)
                                       && rDomain.Equals(senderDomain, StringComparison.OrdinalIgnoreCase);

                        lines.Add($"{shown} ({(isInternal ? "intern" : "extern")})");
                    }
                    var sb = new StringBuilder();
                    sb.AppendLine("Är du säker på att du vill skicka det här mejlet till följande mottagare?");
                    sb.AppendLine();
                    if (lines.Count == 0) sb.AppendLine("• (inga angivna)");
                    else foreach (var l in lines) sb.AppendLine(l);
                    var dr = MessageBox.Show(sb.ToString(), "Bekräfta mottagare",
                                             MessageBoxButtons.YesNo, MessageBoxIcon.Question,
                                             MessageBoxDefaultButton.Button2);
                    if (dr == DialogResult.No) Cancel = true;
                }
                else
                {
                    return;
                }
            }
            catch (Exception ex)
            {
                Cancel = true;
                MessageBox.Show("Fel i bekräftelsen: " + ex.Message, "Fel",
                                MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        private static string GetDomain(string email)
        {
            if (string.IsNullOrWhiteSpace(email)) return null;
            int at = email.LastIndexOf('@');
            if (at < 0 || at == email.Length - 1) return null;
            return email.Substring(at + 1).Trim();
        }
        private string GetCurrentUserPrimarySmtp()
        {
            try
            {
                var ae = this.Application?.Session?.CurrentUser?.AddressEntry;
                var ex = ae?.GetExchangeUser();
                return ex?.PrimarySmtpAddress;
            }
            catch { return null; }
        }
        private static string GetRecipientSmtpBestEffort(Outlook.Recipient r)
        {
            try
            {
                if (r == null) return null;
                if (!string.IsNullOrWhiteSpace(r.Address) && r.Address.Contains("@"))
                    return r.Address;
                var ex = r.AddressEntry?.GetExchangeUser();
                if (!string.IsNullOrWhiteSpace(ex?.PrimarySmtpAddress))
                    return ex.PrimarySmtpAddress;
                return r.Address;
            }
            catch { return null; }
        }
        private void ThisAddIn_Shutdown(object sender, System.EventArgs e)
        {
            // Note: Outlook no longer raises this event. If you have code that 
            //    must run when Outlook shuts down, see https://go.microsoft.com/fwlink/?LinkId=506785
        }

        #region VSTO generated code

        /// <summary>
        /// Required method for Designer support - do not modify
        /// the contents of this method with the code editor.
        /// </summary>
        private void InternalStartup()
        {
            this.Startup += new System.EventHandler(ThisAddIn_Startup);
            this.Shutdown += new System.EventHandler(ThisAddIn_Shutdown);
        }
        
        #endregion
    }
}
