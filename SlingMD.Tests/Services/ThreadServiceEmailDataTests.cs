using System;
using System.Collections.Generic;
using System.IO;
using SlingMD.Outlook.Models;
using SlingMD.Outlook.Services;
using Xunit;

namespace SlingMD.Tests.Services
{
    /// <summary>
    /// <see cref="ThreadService"/> on <see cref="EmailData"/> (SlingMD.Core): thread folder and note
    /// names, the summary note title and folder path, and the thread-debug message through
    /// <see cref="IUserNotifier"/>. The expected names are what the add-in's ThreadService produced
    /// from a <c>MailItem</c> with the same topic, subject and received time before the move
    /// (checked under Mono with Moq doubles). Linked into SlingMD.Core.Tests.
    /// </summary>
    public class ThreadServiceEmailDataTests : IDisposable
    {
        private readonly string _testDir;
        private readonly ObsidianSettings _settings;
        private readonly FileService _fileService;

        public ThreadServiceEmailDataTests()
        {
            _testDir = Path.Combine(Path.GetTempPath(), "SlingMDTests", "ThreadEmailData_" + Guid.NewGuid().ToString("N").Substring(0, 8));
            Directory.CreateDirectory(_testDir);
            _settings = new ObsidianSettings
            {
                VaultBasePath = _testDir,
                VaultName = "Vault",
                InboxFolder = "Inbox",
                ShowThreadDebug = false
            };
            _fileService = new FileService(_settings);
        }

        public void Dispose()
        {
            try
            {
                Directory.Delete(_testDir, true);
            }
            catch (IOException)
            {
            }
        }

        private ThreadService NewService(IUserNotifier notifier = null)
        {
            return new ThreadService(_fileService, new TemplateService(_fileService), _settings, notifier);
        }

        private static EmailData Email(string topic, string subject)
        {
            return new EmailData
            {
                ConversationTopic = topic,
                Subject = subject,
                ReceivedTime = new DateTime(2026, 9, 23, 18, 18, 52)
            };
        }

        private sealed class RecordingNotifier : IUserNotifier
        {
            public readonly List<string> Shown = new List<string>();

            public void ShowWarning(string message, string title)
            {
                Shown.Add("warning|" + title + "|" + message);
            }

            public void ShowInformation(string message, string title)
            {
                Shown.Add("info|" + title + "|" + message);
            }
        }

        [Theory]
        [InlineData("Budget review", "RE: Other", "Budget review-SaraA-CalebB")]
        [InlineData("", "RE: Budget: Q3 / review?", "Budget_ Q3 _ review-SaraA-CalebB")]
        [InlineData(null, "Fwd: Plan", "Plan-SaraA-CalebB")]
        [InlineData("A very long conversation topic that goes on and on beyond fifty characters for sure", "x", "A very long conversation topic that goes on and...-SaraA-CalebB")]
        [InlineData("Résumé — naïve café 日本語", "x", "Résumé — naïve café 日本語-SaraA-CalebB")]
        public void GetThreadFolderName_TopicElseSubject(string topic, string subject, string expected)
        {
            Assert.Equal(expected, NewService().GetThreadFolderName(Email(topic, subject), "ignored", "SaraA", "CalebB"));
        }

        [Theory]
        [InlineData("Budget review", "RE: Other", "2026-09-23 1818-Budget review-SaraA-CalebB")]
        [InlineData("", "RE: Budget: Q3 / review?", "2026-09-23 1818-Budget_ Q3 _ review-SaraA-CalebB")]
        [InlineData(null, "Fwd: Plan", "2026-09-23 1818-Plan-SaraA-CalebB")]
        public void GetThreadNoteName_TimestampThenFolderName(string topic, string subject, string expected)
        {
            Assert.Equal(expected, NewService().GetThreadNoteName(Email(topic, subject), "ignored", "SaraA", "CalebB"));
        }

        [Fact]
        public void CompatibleConversationId_ReusesLegacyThreadWithoutChangingItsNotes()
        {
            string inbox = _fileService.GetInboxPath();
            Directory.CreateDirectory(inbox);
            string path = Path.Combine(inbox, "Old.md");
            string original = "---\nthreadId: \"legacy-id\"\ndate: \"2026-01-01T10:00:00\"\n---\nUser edits\n";
            File.WriteAllText(path, original);
            Assert.Equal("legacy-id", NewService().ResolveCompatibleConversationId("current-id", "legacy-id", inbox));
            Assert.Equal(original, File.ReadAllText(path));
            File.WriteAllText(Path.Combine(inbox, "New.md"), "---\nthreadId: \"current-id\"\n---\n");
            Assert.Equal("current-id", NewService().ResolveCompatibleConversationId("current-id", "legacy-id", inbox));
        }

        [Fact]
        public void CompatibleConversationId_NoLegacyMatchKeepsCurrentId()
        {
            string inbox = _fileService.GetInboxPath();
            Assert.Equal("current-id", NewService().ResolveCompatibleConversationId("current-id", "legacy-id", inbox));
            Assert.Equal("current-id", NewService().ResolveCompatibleConversationId("current-id", "", inbox));
        }

        [Fact]
        public void ResuffixThreadNotes_DoesNotUseUtcDatesFromTheBody()
        {
            string folder = Path.Combine(_fileService.GetInboxPath(), "Body dates");
            Directory.CreateDirectory(folder);
            string path = Path.Combine(folder, "Body.md");
            File.WriteAllText(path, "---\ntitle: \"Body\"\n---\ndateUtc: \"2026-11-01T07:00:00Z\"\n");
            NewService().ResuffixThreadNotes(folder, "Body dates");
            Assert.True(File.Exists(path));
        }

        [Fact]
        public void FindExistingThread_OldLocalDateAndNewUtcDate_OrderByTheRealMoment()
        {
            string inbox = _fileService.GetInboxPath();
            DateTime legacyLocal = new DateTime(2026, 9, 23, 10, 0, 0);
            DateTime legacyInstant = DateTime.SpecifyKind(legacyLocal, DateTimeKind.Local).ToUniversalTime();
            string newerFolderInstant = legacyInstant.AddHours(-1).ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", System.Globalization.CultureInfo.InvariantCulture);
            string oldFolder = Path.Combine(inbox, "Old thread folder");
            string newFolder = Path.Combine(inbox, "New thread folder");
            Directory.CreateDirectory(oldFolder);
            Directory.CreateDirectory(newFolder);
            File.WriteAllText(Path.Combine(oldFolder, "0-Old.md"), "---\nthreadId: \"MIXED-thread\"\n---\n");
            File.WriteAllText(Path.Combine(oldFolder, "Old.md"), "---\nthreadId: \"MIXED-thread\"\ndate: \"2026-09-23T10:00:00\"\n---\n");
            File.WriteAllText(Path.Combine(newFolder, "0-New.md"), "---\nthreadId: \"MIXED-thread\"\n---\n");
            // An hour before the old note in real time; its readable date is later only by wall-clock digits.
            File.WriteAllText(Path.Combine(newFolder, "New.md"), "---\nthreadId: \"MIXED-thread\"\ndate: \"2026-09-23T12:00:00\"\ndateUtc: \"" + newerFolderInstant + "\"\n---\n");

            var existing = NewService().FindExistingThread("MIXED-thread", inbox);

            Assert.Equal("New thread folder", existing.earliestEmailThreadName);
        }

        [Fact]
        public void ResuffixThreadNotes_OldLocalDateAndNewUtcDate_KeepEveryName()
        {
            string folder = Path.Combine(_fileService.GetInboxPath(), "Mixed names");
            Directory.CreateDirectory(folder);
            File.WriteAllText(Path.Combine(folder, "0-Mixed names.md"), "---\nthreadId: \"MIXED2\"\n---\n");
            File.WriteAllText(Path.Combine(folder, "2026-09-23_100000_Old.md"), "---\nthreadId: \"MIXED2\"\ndate: \"2026-09-23T10:00:00\"\n---\n");
            File.WriteAllText(Path.Combine(folder, "2026-09-23_150000_New.md"), "---\nthreadId: \"MIXED2\"\ndate: \"2026-09-23T10:00:00\"\ndateUtc: \"2026-09-23T15:00:00Z\"\n---\n");

            NewService().ResuffixThreadNotes(folder, "Mixed names");

            Assert.True(File.Exists(Path.Combine(folder, "2026-09-23_100000_Old.md")));
            Assert.True(File.Exists(Path.Combine(folder, "2026-09-23_150000_New.md")));
        }

        [Fact]
        public void ThreadDates_PreferUtcWhenLocalClocksDisagree()
        {
            string inbox = _fileService.GetInboxPath();
            string folder = Path.Combine(inbox, "Timezone thread");
            Directory.CreateDirectory(folder);
            File.WriteAllText(Path.Combine(folder, "0-Timezone thread.md"), "---\nthreadId: \"UTC-thread\"\n---\n");
            File.WriteAllText(Path.Combine(folder, "Early.md"), "---\nthreadId: \"UTC-thread\"\ndate: \"2026-11-01T09:00:00\"\ndateUtc: \"2026-11-01T07:00:00Z\"\n---\n");
            File.WriteAllText(Path.Combine(folder, "Late.md"), "---\nthreadId: \"UTC-thread\"\ndate: \"2026-11-01T01:30:00\"\ndateUtc: \"2026-11-01T07:30:00Z\"\n---\n");
            ThreadService service = NewService();
            var existing = service.FindExistingThread("UTC-thread", inbox);
            Assert.Equal(new DateTime(2026, 11, 1, 7, 0, 0, DateTimeKind.Utc), existing.earliestEmailDate);
            service.ResuffixThreadNotes(folder, "Timezone thread");
            Assert.Contains(Directory.GetFiles(folder), file => Path.GetFileName(file).StartsWith("2026-11-01_070000_"));
            Assert.Contains(Directory.GetFiles(folder), file => Path.GetFileName(file).StartsWith("2026-11-01_073000_"));
        }

        [Fact]
        public void GetThreadFolderName_TrailingDotInNames_IsDropped()
        {
            Assert.Equal("Budget-Robert Smith Jr.-Jr", NewService().GetThreadFolderName(Email("Budget", "x"), "", "Robert Smith Jr.", "Jr."));
        }

        [Fact]
        public void UpdateThreadNote_NoTopic_TitleFromSubjectAndVaultRelativeFolder()
        {
            string folder = Path.Combine(_testDir, "Vault", "Inbox", "T1");
            Directory.CreateDirectory(folder);
            string summary = Path.Combine(folder, "0-T1.md");

            NewService().UpdateThreadNote(folder, summary, "ID1", "T1", Email(null, "RE: Budget")).Wait();

            // The built-in thread template is a verbatim string, so its line endings are whatever the
            // source file was checked out with (CRLF on Windows with text=auto); compare with \n only.
            string content = File.ReadAllText(summary).Replace("\r\n", "\n");
            Assert.StartsWith("---\ntitle: \"Budget\"\ntype: email-thread\nthreadId: \"ID1\"\ntags: [email-thread]\n---\n\n# Budget\n\n", content);
            Assert.Contains("dv.pages('\"Inbox/T1\"')", content);
        }

        [Fact]
        public void UpdateThreadNote_EmptyTopic_TitleFromSubject()
        {
            // The folder name already treats an empty topic like a missing one; the title used ??
            // and came out empty ("title: \"\"", "# ").
            string folder = Path.Combine(_testDir, "Vault", "Inbox", "T2");
            Directory.CreateDirectory(folder);
            string summary = Path.Combine(folder, "0-T2.md");

            NewService().UpdateThreadNote(folder, summary, "ID2", "T2", Email("", "RE: Budget")).Wait();

            string content = File.ReadAllText(summary).Replace("\r\n", "\n");
            Assert.StartsWith("---\ntitle: \"Budget\"\n", content);
            Assert.Contains("\n# Budget\n", content);
        }

        private static void WriteNote(string folder, string name, string threadId, string date)
        {
            File.WriteAllText(Path.Combine(folder, name),
                "---\nthreadId: \"" + threadId + "\"\ndate: \"" + date + "\"\n---\n\nBody");
        }

        [Fact]
        public void ResuffixThreadNotes_CustomDateFormat_ParsedTheWayItWasWritten()
        {
            // EmailDateFormat "MM/dd/yyyy h:mm tt" (an example in the settings help) is written with
            // the invariant culture. Parsing it back with the PC's culture read "04/09/2026" as
            // 4 September under en-GB, which put the notes in the wrong order and dated them wrongly.
            System.Globalization.CultureInfo original = System.Globalization.CultureInfo.CurrentCulture;
            try
            {
                System.Globalization.CultureInfo british = (System.Globalization.CultureInfo)new System.Globalization.CultureInfo("en-GB").Clone();
                british.DateTimeFormat.ShortDatePattern = "dd/MM/yyyy";
                System.Globalization.CultureInfo.CurrentCulture = british;
                _settings.EmailDateFormat = "MM/dd/yyyy h:mm tt";
                string folder = Path.Combine(_testDir, "Vault", "Inbox", "Budget-SaraA-CalebB");
                Directory.CreateDirectory(folder);
                WriteNote(folder, "a.md", "ID1", "04/09/2026 2:05 PM");
                WriteNote(folder, "b.md", "ID1", "05/01/2026 9:00 AM");

                NewService().ResuffixThreadNotes(folder, "Budget");

                List<string> names = new List<string>(Directory.GetFiles(folder, "*.md"));
                names = names.ConvertAll(Path.GetFileName);
                names.Sort(StringComparer.Ordinal);
                Assert.Equal(2, names.Count);
                Assert.StartsWith("2026-04-09_140500", names[0]);
                Assert.StartsWith("2026-05-01_090000", names[1]);
            }
            finally
            {
                System.Globalization.CultureInfo.CurrentCulture = original;
            }
        }

        [Fact]
        public void FindExistingThread_CustomDateFormat_FindsTheEarliestEmail()
        {
            // FindExistingThread only knew the four ISO-style shapes, so with a custom EmailDateFormat
            // it never learnt the thread's earliest date.
            _settings.EmailDateFormat = "dd.MM.yyyy HH:mm";
            string inbox = Path.Combine(_testDir, "Vault", "Inbox");
            Directory.CreateDirectory(inbox);
            WriteNote(inbox, "later.md", "ID3", "23.09.2026 18:18");
            WriteNote(inbox, "earlier.md", "ID3", "02.09.2026 08:00");

            var result = NewService().FindExistingThread("ID3", inbox);

            Assert.Equal(2, result.emailCount);
            Assert.Equal(new DateTime(2026, 9, 2, 8, 0, 0), result.earliestEmailDate);
        }

        [Fact]
        public void TryParseNoteDate_IsoAndLegacyShapes_StillParse()
        {
            Assert.True(ThreadService.TryParseNoteDate("2026-09-23T18:18:52", out DateTime iso));
            Assert.Equal(new DateTime(2026, 9, 23, 18, 18, 52), iso);
            Assert.True(ThreadService.TryParseNoteDate("2026-09-23 18:18", out DateTime legacy));
            Assert.Equal(new DateTime(2026, 9, 23, 18, 18, 0), legacy);
        }

        [Fact]
        public void FindExistingThread_ShowThreadDebug_ShowsTheMatchesThroughTheNotifier()
        {
            _settings.ShowThreadDebug = true;
            string inbox = Path.Combine(_testDir, "Vault", "Inbox");
            Directory.CreateDirectory(inbox);
            File.WriteAllText(Path.Combine(inbox, "a.md"), "---\nthreadId: \"ID1\"\ndate: \"2026-09-23 18:18:52\"\n---\n\nBody");
            RecordingNotifier notifier = new RecordingNotifier();

            var result = NewService(notifier).FindExistingThread("ID1", inbox);

            Assert.True(result.hasExistingThread);
            Assert.Single(notifier.Shown);
            Assert.StartsWith("info|Thread Match Details|Found 1 existing emails with thread ID: ID1", notifier.Shown[0]);
        }

        [Fact]
        public void FindExistingThread_DebugOff_ShowsNothing()
        {
            string inbox = Path.Combine(_testDir, "Vault", "Inbox");
            Directory.CreateDirectory(inbox);
            File.WriteAllText(Path.Combine(inbox, "a.md"), "---\nthreadId: \"ID1\"\ndate: \"2026-09-23 18:18:52\"\n---\n\nBody");
            RecordingNotifier notifier = new RecordingNotifier();

            NewService(notifier).FindExistingThread("ID1", inbox);

            Assert.Empty(notifier.Shown);
        }
    }
}
