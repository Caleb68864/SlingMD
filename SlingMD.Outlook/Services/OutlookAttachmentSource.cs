using System;
using Microsoft.Office.Interop.Outlook;
using SlingMD.Outlook.Infrastructure;
using SlingMD.Outlook.Models;
using Logger = SlingMD.Outlook.Helpers.Logger;

namespace SlingMD.Outlook.Services
{
    internal sealed class OutlookAttachmentSource : IAttachmentSource
    {
        private readonly Attachments _attachments;

        public OutlookAttachmentSource(MailItem mail)
        {
            _attachments = mail.Attachments;
        }

        public int Count => _attachments.Count;

        public IAttachmentEntry Open(int index)
        {
            return new OutlookAttachmentEntry(_attachments[index]);
        }

        public void Dispose()
        {
            if (_attachments != null)
            {
                System.Runtime.InteropServices.Marshal.ReleaseComObject(_attachments);
            }
        }

        private sealed class OutlookAttachmentEntry : IAttachmentEntry
        {
            private readonly Attachment _attachment;

            public OutlookAttachmentEntry(Attachment attachment)
            {
                _attachment = attachment;
            }

            public string FileName => _attachment.FileName;

            public void SaveAsFile(string fullPath)
            {
                _attachment.SaveAsFile(fullPath);
            }

            public void Dispose()
            {
                if (_attachment != null)
                {
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(_attachment);
                }
            }

            public AttachmentSignals ReadSignals()
            {
                AttachmentSignals signals = new AttachmentSignals();
                try
                {
                    signals.IsEmbeddedItem = _attachment.Type == OlAttachmentType.olEmbeddeditem;
                }
                catch (System.Exception ex)
                {
                    Logger.Instance.Debug($"AttachmentService.ReadSignals: could not read attachment Type: {ex.Message}");
                }

                PropertyAccessor pa = null;
                try
                {
                    pa = _attachment.PropertyAccessor;
                }
                catch (System.Exception ex)
                {
                    Logger.Instance.Debug($"AttachmentService.ReadSignals: PropertyAccessor unavailable: {ex.Message}");
                }

                if (pa != null)
                {
                    try
                    {
                        object hidden = pa.GetProperty(MapiPropertyTags.PrAttachHidden);
                        signals.IsHidden = hidden != null && Convert.ToBoolean(hidden);
                    }
                    catch (System.Exception ex)
                    {
                        Logger.Instance.Debug($"AttachmentService.ReadSignals: PrAttachHidden unavailable: {ex.Message}");
                    }

                    try
                    {
                        object flags = pa.GetProperty(MapiPropertyTags.PrAttachFlags);
                        if (flags != null)
                        {
                            int flagsValue = Convert.ToInt32(flags);
                            signals.HasMhtmlRef = (flagsValue & 0x4) != 0;
                        }
                    }
                    catch (System.Exception ex)
                    {
                        Logger.Instance.Debug($"AttachmentService.ReadSignals: PrAttachFlags unavailable: {ex.Message}");
                    }

                    try
                    {
                        object contentId = pa.GetProperty(MapiPropertyTags.PrAttachContentId);
                        signals.ContentId = contentId?.ToString();
                    }
                    catch (System.Exception ex)
                    {
                        Logger.Instance.Debug($"AttachmentService.ReadSignals: PrAttachContentId unavailable: {ex.Message}");
                    }

                    System.Runtime.InteropServices.Marshal.ReleaseComObject(pa);
                }

                return signals;
            }
        }
    }
}
