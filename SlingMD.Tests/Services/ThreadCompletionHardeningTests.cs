using System;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using SlingMD.Outlook.Models;
using SlingMD.Outlook.Services;
using SlingMD.Outlook.Services.Formatting;
using Xunit;

namespace SlingMD.Tests.Services
{
    public class ThreadCompletionHardeningTests : IDisposable
    {
        private readonly string _root = Path.Combine(Path.GetTempPath(), "SlingMD-tc-hard-" + Guid.NewGuid().ToString("N"));

        public void Dispose()
        {
            try
            {
                foreach (string d in Directory.GetDirectories(_root, "*", SearchOption.AllDirectories))
                {
#if NET7_0_OR_GREATER
                    if (!RuntimeInformation.IsOSPlatform(OSPlatform.Windows)) File.SetUnixFileMode(d, (UnixFileMode)0x1ED);
#endif
                }
                Directory.Delete(_root, true);
            }
            catch (Exception) { }
        }

        private ThreadCompletionService Service()
        {
            ObsidianSettings settings = new ObsidianSettings { VaultBasePath = _root, VaultName = "Vault", InboxFolder = "Inbox" };
            return new ThreadCompletionService(new FileService(settings), settings);
        }

        private static string Note(string threadId, string entryId)
        {
            return "---\nthreadId: \"" + threadId + "\"\nentryId: \"" + entryId + "\"\n---\n\nbody\n";
        }

#if NET7_0_OR_GREATER
        [Fact]
        public void UnreadableSubfolder_DoesNotHideTheNotesInReadableFolders()
        {
            if (RuntimeInformation.IsOSPlatform(OSPlatform.Windows)) return;
            string inbox = Path.Combine(_root, "Vault", "Inbox");
            Directory.CreateDirectory(Path.Combine(inbox, "a"));
            Directory.CreateDirectory(Path.Combine(inbox, "locked"));
            File.WriteAllText(Path.Combine(inbox, "a", "one.md"), Note("T1", "E1"));
            File.SetUnixFileMode(Path.Combine(inbox, "locked"), (UnixFileMode)0);
            if (Directory.Exists(Path.Combine(inbox, "locked")) && CanList(Path.Combine(inbox, "locked"))) return; // running as root

            var ids = Service().GetExistingEntryIds("T1");
            Assert.Contains("E1", ids);
        }

        private static bool CanList(string dir)
        {
            try { Directory.GetFiles(dir); return true; } catch (UnauthorizedAccessException) { return false; }
        }

#endif

        [Fact]
        public void BodyText_ThatQuotesFrontmatterKeys_IsNotTreatedAsFrontmatter()
        {
            string inbox = Path.Combine(_root, "Vault", "Inbox");
            Directory.CreateDirectory(inbox);
            // A note with no threadId of its own whose body quotes another note's front matter.
            File.WriteAllText(Path.Combine(inbox, "quote.md"),
                "---\ntitle: \"x\"\n---\n\nSee:\nthreadId: \"T1\"\nentryId: \"E-from-quote\"\n");
            var ids = Service().GetExistingEntryIds("T1");
            Assert.DoesNotContain("E-from-quote", ids);
        }

        [Fact]
        public void FrontmatterReader_ReadsOnlyTheFrontmatterBlock()
        {
            FrontmatterReader reader = new FrontmatterReader();
            string withCrlf = "---\r\nthreadId: \"A\"\r\n---\r\nthreadId: \"B\"\r\n";
            Assert.Equal("A", reader.ExtractThreadId(withCrlf));
            string bom = "﻿---\nentryId: \"E\"\n---\n";
            Assert.Equal("E", reader.ExtractEntryId(bom));
            Assert.Null(reader.ExtractThreadId("---\ntitle: \"t\"\n---\nthreadId: \"B\"\n"));
            // No front matter at all: the whole text is still searched (existing behaviour).
            Assert.Equal("C", reader.ExtractThreadId("threadId: \"C\""));
            // Unterminated block: still read.
            Assert.Equal("D", reader.ExtractThreadId("---\nthreadId: \"D\"\n"));
        }
    }
}
