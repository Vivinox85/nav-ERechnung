using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Net;
using System.Net.Mail;
using System.Text;
using System.Threading;
using System.Threading.Tasks;

namespace ERechnung.Models
{
    internal class Mailer
    {
        SmtpClient client;
        MailMessage statusMail;
        public void Setup(string server, int port, bool ssl, string user, string password)
        {
            this.client = new SmtpClient(server, port);
            if (user != ""){
                NetworkCredential credentials = new NetworkCredential(user, password);
                this.client.Credentials = credentials;
            }
        }
        public bool SendEmail(string from, string to, string subject, string body, string eRechnungPDF, string cc="", string bcc="")
        {
            MailAddress fromAddress = new MailAddress(from);
            MailAddress toAddress = new MailAddress(to);
            MailMessage message = new MailMessage(fromAddress, toAddress);
            message.Body = body;
            message.Subject = subject;
            bool mailSent = false;
            if (!string.IsNullOrEmpty(cc))
            {
                MailAddress ccAddress = new MailAddress(cc);
                message.CC.Add(ccAddress);
            }
            if (!string.IsNullOrEmpty(bcc))
            {
                MailAddress bccAddress = new MailAddress(bcc);
                message.Bcc.Add(bccAddress);
            }
            if (IsAttachmentLocked(new FileInfo(eRechnungPDF)))
            {
                Thread.Sleep(2000); // Wait for 2 seconds before retrying
            }
            if (IsAttachmentLocked(new FileInfo(eRechnungPDF)))
            {
                throw new IOException($"The file {eRechnungPDF} is still locked and cannot be attached to the email.");
            }
            message.Attachments.Add(new Attachment(eRechnungPDF, System.Net.Mime.MediaTypeNames.Application.Pdf));
            try
            {
                client.Send(message);
                mailSent = true;

            }
            catch (Exception)
            {
                mailSent = false;
            }

            return mailSent;
        }

        private bool IsAttachmentLocked(FileInfo file)
        {
            try
            {
                using (FileStream stream = file.Open(FileMode.Open, FileAccess.ReadWrite, FileShare.None))
                {
                    stream.Close();
                }
                return false;

            }
            catch (IOException)
            {
                return true;
            }
        }

        public void PrepareStatusMail(string from, string to, string subject, string bodyStart = "", string cc = "", string bcc = "")
        {
            MailAddress fromAddress = new MailAddress(from);
            MailAddress toAddress = new MailAddress(to);
            this.statusMail = new MailMessage(fromAddress, toAddress);
            this.statusMail.Body = bodyStart;
            this.statusMail.Subject = subject;
            if (!string.IsNullOrEmpty(cc))
            {
                MailAddress ccAddress = new MailAddress(cc);
                this.statusMail.CC.Add(ccAddress);
            }
            if (!string.IsNullOrEmpty(bcc))
            {
                MailAddress bccAddress = new MailAddress(bcc);
                this.statusMail.Bcc.Add(bccAddress);
            }
        }

        public void AddStatusMailBodyLine(string line)
        {
            if (this.statusMail != null)
            {
                this.statusMail.Body += Environment.NewLine + line;
            }
            else
            {
                throw new InvalidOperationException("Status mail has not been prepared. Call PrepareStatusMail first.");
            }
        }

        public bool SendStatusMail()
        {
            if (this.statusMail == null)
            {
                throw new InvalidOperationException("Status mail has not been prepared. Call PrepareStatusMail first.");
            }
            try
            {
                client.Send(this.statusMail);
                return true;
            }
            catch (Exception)
            {
                return false;
            }
        }
    }
}
