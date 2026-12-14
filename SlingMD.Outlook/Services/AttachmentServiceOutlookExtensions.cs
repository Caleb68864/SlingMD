using Microsoft.Office.Interop.Outlook;

namespace SlingMD.Outlook.Services
{
    public static class AttachmentServiceOutlookExtensions
    {
        public static SlingMD.Outlook.Models.AttachmentInfo ProcessAttachments(this AttachmentService service, MailItem mail, string noteFilePath)
        {
            return service.ProcessAttachments(() => new OutlookAttachmentSource(mail), noteFilePath);
        }
    }
}
