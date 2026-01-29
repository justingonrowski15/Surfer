
using System;
using System.Net;
using System.Net.Mail;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public static class modComSMTP
    {
        // Konstansok az eredeti VB6 kódból
        private const int cdoSendUsingPickup = 1;
        private const int cdoSendUsingPort = 2; // Must use this to use Delivery Notification
        private const int cdoAnonymous = 0;
        private const int cdoBasic = 1; // clear text
        private const int cdoNTLM = 2; // NTLM
        // Delivery Status Notifications
        private const int cdoDSNDefault = 0; // None
        private const int cdoDSNNever = 1; // None
        private const int cdoDSNFailure = 2; // Failure
        private const int cdoDSNSuccess = 4; // Success
        private const int cdoDSNDelay = 8; // Delay
        private const int cdoDSNSuccessFailOrDelay = 14; // Success, failure or delay

        public static bool sendEmail(
            string smtpServer,
            int smtpPort,
            int smtpNeedsAuthentication,
            string senderUserName,
            string senderPassword,
            int useSSL,
            string eSendTo,
            string eFrom,
            string eSender,
            string eReplayTo,
            string eSubject,
            string eHtmlBody,
            string eOrganization,
            string eAttachment)
        {
            try
            {
                using (var message = new MailMessage())
                {
                    // Címzettek beállítása
                    message.To.Add(eSendTo);
                    
                    // Feladó címének parsolása (pl. "feedback <42feedback@gmail.com>")
                    if (eFrom.Contains("<") && eFrom.Contains(">"))
                    {
                        int startIndex = eFrom.IndexOf("<") + 1;
                        int endIndex = eFrom.IndexOf(">");
                        string email = eFrom.Substring(startIndex, endIndex - startIndex);
                        string displayName = eFrom.Substring(0, eFrom.IndexOf("<")).Trim();
                        message.From = new MailAddress(email, displayName);
                    }
                    else
                    {
                        message.From = new MailAddress(eFrom);
                    }

                    // ReplyTo beállítása
                    if (!string.IsNullOrEmpty(eReplayTo))
                    {
                        message.ReplyToList.Add(eReplayTo);
                    }

                    // Tárgy és törzs
                    message.Subject = eSubject;
                    message.Body = eHtmlBody;
                    message.IsBodyHtml = true;

                    // BCC hozzáadása (hardcoded az eredeti kódban)
                    message.Bcc.Add("rherfort@digikabel.hu");

                    // Melléklet hozzáadása, ha van
                    if (!string.IsNullOrEmpty(eAttachment) && eAttachment.Length > 0)
                    {
                        message.Attachments.Add(new Attachment(eAttachment));
                    }

                    // SMTP kliens konfigurálása
                    using (var smtp = new SmtpClient(smtpServer, smtpPort))
                    {
                        smtp.EnableSsl = useSSL == 1;
                        
                        if (smtpNeedsAuthentication == 1)
                        {
                            smtp.Credentials = new NetworkCredential(senderUserName, senderPassword);
                        }

                        smtp.Send(message);
                    }
                }

                return true;
            }
            catch
            {
                return false;
            }
        }
    }
}

