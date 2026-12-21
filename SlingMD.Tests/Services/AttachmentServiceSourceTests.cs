using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using SlingMD.Outlook.Models;
using SlingMD.Outlook.Services;
using Xunit;

namespace SlingMD.Tests.Services
{
    public class AttachmentServiceSourceTests
    {
        [Fact]
        public void ZeroAttachments_DisposesSource_AndDoesNotCreateFolder()
        {
            using (TemporaryVault vault = new TemporaryVault())
            {
                FakeSource source = new FakeSource();
                AttachmentInfo info = vault.Service.ProcessAttachments(() => source, vault.NotePath);
                Assert.Equal(0, info.TotalCount);
                Assert.Equal(1, source.DisposeCount);
                Assert.False(Directory.Exists(vault.InboxPath));
            }
        }

        [Fact]
        public void RealAttachments_AreSavedWithCleanNames_AndEntriesDisposed()
        {
            using (TemporaryVault vault = new TemporaryVault())
            {
                FakeEntry first = new FakeEntry("first report?.pdf", new byte[] { 1, 2 });
                FakeEntry second = new FakeEntry("second report.pdf", new byte[] { 3, 4 });
                FakeSource source = new FakeSource(first, second);
                AttachmentInfo info = vault.Service.ProcessAttachments(() => source, vault.NotePath);
                Assert.Equal(2, info.SavedAttachments.Count);
                Assert.Equal("first report_.pdf", info.SavedAttachments[0].Filename);
                Assert.Equal(new byte[] { 1, 2 }, File.ReadAllBytes(info.SavedAttachments[0].FullPath));
                Assert.Equal(new byte[] { 3, 4 }, File.ReadAllBytes(info.SavedAttachments[1].FullPath));
                Assert.Equal(1, first.DisposeCount);
                Assert.Equal(1, second.DisposeCount);
            }
        }

        [Fact]
        public void InlineAttachment_IsSkippedWhenInlineSavingDisabled()
        {
            using (TemporaryVault vault = new TemporaryVault(saveInline: false))
            {
                FakeEntry inline = new FakeEntry("inline.png", new byte[] { 9 }, new AttachmentSignals { ContentId = "logo" });
                AttachmentInfo info = vault.Service.ProcessAttachments(() => new FakeSource(inline), vault.NotePath);
                Assert.Empty(info.SavedAttachments);
                Assert.Equal(1, inline.DisposeCount);
            }
        }

        [Fact]
        public void SaveFailure_DoesNotPreventLaterAttachments()
        {
            using (TemporaryVault vault = new TemporaryVault())
            {
                FakeEntry failed = new FakeEntry("bad.pdf", new byte[] { 1 }) { SaveFailure = true };
                FakeEntry good = new FakeEntry("good.pdf", new byte[] { 2 });
                AttachmentInfo info = vault.Service.ProcessAttachments(() => new FakeSource(failed, good), vault.NotePath);
                Assert.Single(info.SavedAttachments);
                Assert.Equal("good.pdf", info.SavedAttachments[0].Filename);
                Assert.Equal(1, failed.DisposeCount);
                Assert.Equal(1, good.DisposeCount);
            }
        }

        [Fact]
        public void SignalFailure_SkipsEntryAndContinues()
        {
            using (TemporaryVault vault = new TemporaryVault())
            {
                FakeEntry failed = new FakeEntry("bad.pdf", new byte[] { 1 }) { SignalFailure = true };
                FakeEntry good = new FakeEntry("good.pdf", new byte[] { 2 });
                AttachmentInfo info = vault.Service.ProcessAttachments(() => new FakeSource(failed, good), vault.NotePath);
                Assert.Single(info.SavedAttachments);
                Assert.Equal(1, failed.DisposeCount);
                Assert.Equal(1, good.DisposeCount);
            }
        }

        [Fact]
        public void SourceFactoryFailure_ReturnsEmptyInfo()
        {
            using (TemporaryVault vault = new TemporaryVault())
            {
                AttachmentInfo info = vault.Service.ProcessAttachments(() => throw new InvalidOperationException("open"), vault.NotePath);
                Assert.Equal(0, info.TotalCount);
                Assert.Empty(info.SavedAttachments);
            }
        }

        [Fact]
        public void SkippedAttachments_RemoveEmptyPerNoteFolder()
        {
            using (TemporaryVault vault = new TemporaryVault(mode: AttachmentStorageMode.SubfolderPerNote, saveReal: false, saveInline: false))
            {
                FakeEntry entry = new FakeEntry("skip.pdf", new byte[] { 1 });
                vault.Service.ProcessAttachments(() => new FakeSource(entry), vault.NotePath);
                Assert.False(Directory.Exists(Path.Combine(vault.InboxPath, "email")));
                Assert.Equal(1, entry.DisposeCount);
            }
        }

        [Theory]
        [InlineData("..")]
        [InlineData(".")]
        [InlineData("...")]
        [InlineData("   ")]
        [InlineData("..\\..\\evil.dll")]
        [InlineData("../../evil.dll")]
        [InlineData("con.txt")]
        [InlineData("NUL")]
        [InlineData("report.pdf.")]
        [InlineData("report.pdf  ")]
        public void HostileAttachmentNames_StayInTargetFolder_AndAreWindowsSafe(string hostile)
        {
            using (TemporaryVault vault = new TemporaryVault())
            {
                FakeEntry entry = new FakeEntry(hostile, new byte[] { 1 });
                AttachmentInfo info = vault.Service.ProcessAttachments(() => new FakeSource(entry), vault.NotePath);
                Assert.Single(info.SavedAttachments);
                string saved = info.SavedAttachments[0].FullPath;
                Assert.Equal(Path.GetFullPath(vault.InboxPath), Path.GetDirectoryName(Path.GetFullPath(saved)));
                string name = info.SavedAttachments[0].Filename;
                Assert.False(string.IsNullOrWhiteSpace(name));
                Assert.NotEqual(".", name);
                Assert.NotEqual("..", name);
                Assert.False(name.EndsWith(".") || name.EndsWith(" "), "Windows drops a trailing dot or space: " + name);
                Assert.False(SlingMD.Outlook.Services.Formatting.FileNameSanitizer.IsReservedDeviceName(name), name);
            }
        }

        [Theory]
        [InlineData(100)]
        [InlineData(101)]
        [InlineData(130)]
        [InlineData(131)]
        [InlineData(150)]
        [InlineData(151)]
        public void VeryLongAttachmentName_IsTruncatedWithoutSplittingASurrogatePair(int prefix)
        {
            using (TemporaryVault vault = new TemporaryVault())
            {
                string longName = new string('a', prefix) + string.Concat(Enumerable.Repeat("\U0001F600", 200)) + ".pdf";
                FakeEntry entry = new FakeEntry(longName, new byte[] { 1 });
                AttachmentInfo info = vault.Service.ProcessAttachments(() => new FakeSource(entry), vault.NotePath);
                Assert.Single(info.SavedAttachments);
                string name = info.SavedAttachments[0].Filename;
                for (int i = 0; i < name.Length; i++)
                {
                    if (char.IsHighSurrogate(name[i])) { Assert.True(i + 1 < name.Length && char.IsLowSurrogate(name[i + 1]), "lone high surrogate"); i++; }
                    else Assert.False(char.IsLowSurrogate(name[i]), "lone low surrogate");
                }
                Assert.EndsWith(".pdf", name);
            }
        }

        [Theory]
        [InlineData("README", "README")]
        [InlineData("Makefile", "Makefile")]
        [InlineData("...*", "attachment.dat")]
        [InlineData("?.pdf", ".pdf")]
        public void ExtensionlessAndOddNames_AreKeptOrDefaulted(string raw, string expected)
        {
            using (TemporaryVault vault = new TemporaryVault())
            {
                FakeEntry entry = new FakeEntry(raw, new byte[] { 1 });
                AttachmentInfo info = vault.Service.ProcessAttachments(() => new FakeSource(entry), vault.NotePath);
                Assert.Single(info.SavedAttachments);
                Assert.Equal(expected, info.SavedAttachments[0].Filename);
            }
        }

        [Fact]
        public void HugeExtension_StillSavesInsideThePathBudget()
        {
            using (TemporaryVault vault = new TemporaryVault())
            {
                FakeEntry entry = new FakeEntry("report." + new string('x', 400), new byte[] { 1 });
                AttachmentInfo info = vault.Service.ProcessAttachments(() => new FakeSource(entry), vault.NotePath);
                Assert.Single(info.SavedAttachments);
                Assert.True(info.SavedAttachments[0].FullPath.Length <= 240, "path " + info.SavedAttachments[0].FullPath.Length);
            }
        }

        private sealed class TemporaryVault : IDisposable
        {
            private readonly string _root = Path.Combine(Path.GetTempPath(), "SlingMD-attachment-tests-" + Guid.NewGuid().ToString("N"));
            public string InboxPath => Path.Combine(_root, "Inbox");
            public string NotePath => Path.Combine(InboxPath, "email.md");
            public AttachmentService Service { get; }

            public TemporaryVault(bool saveInline = true, bool saveReal = true, AttachmentStorageMode mode = AttachmentStorageMode.SameAsNote)
            {
                ObsidianSettings settings = new ObsidianSettings
                {
                    VaultBasePath = _root,
                    VaultName = "Vault",
                    AttachmentStorageMode = mode,
                    SaveInlineImages = saveInline,
                    SaveRealAttachments = saveReal
                };
                Service = new AttachmentService(settings, new FileService(settings));
            }

            public void Dispose()
            {
                if (Directory.Exists(_root)) Directory.Delete(_root, true);
            }
        }

        private sealed class FakeSource : IAttachmentSource
        {
            private readonly List<IAttachmentEntry> _entries;
            public int DisposeCount { get; private set; }
            public int Count => _entries.Count;
            public FakeSource(params IAttachmentEntry[] entries) { _entries = entries.ToList(); }
            public IAttachmentEntry Open(int index) { return _entries[index - 1]; }
            public void Dispose() { DisposeCount++; }
        }

        private sealed class FakeEntry : IAttachmentEntry
        {
            private readonly byte[] _bytes;
            private readonly AttachmentSignals _signals;
            public string FileName { get; }
            public bool SaveFailure { get; set; }
            public bool SignalFailure { get; set; }
            public int DisposeCount { get; private set; }
            public FakeEntry(string fileName, byte[] bytes, AttachmentSignals signals = default(AttachmentSignals))
            { FileName = fileName; _bytes = bytes; _signals = signals; }
            public AttachmentSignals ReadSignals()
            { if (SignalFailure) throw new InvalidOperationException("signals"); return _signals; }
            public void SaveAsFile(string fullPath)
            { if (SaveFailure) throw new InvalidOperationException("save"); File.WriteAllBytes(fullPath, _bytes); }
            public void Dispose() { DisposeCount++; }
        }
    }
}
