using System;
using SlingMD.Outlook.Models;

namespace SlingMD.Outlook.Services
{
    public interface IAttachmentSource : IDisposable
    {
        int Count { get; }
        /// <summary>Opens the 1-based attachment index. The caller disposes the entry.</summary>
        IAttachmentEntry Open(int index);
    }

    public interface IAttachmentEntry : IDisposable
    {
        string FileName { get; }
        AttachmentSignals ReadSignals();
        void SaveAsFile(string fullPath);
    }
}
