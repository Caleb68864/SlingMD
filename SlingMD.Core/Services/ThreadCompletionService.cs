using System;
using System.Collections.Generic;
using System.IO;
using SlingMD.Outlook.Models;
using SlingMD.Outlook.Services.Formatting;

namespace SlingMD.Outlook.Services
{
    /// <summary>
    /// Finds emails in a conversation that have not yet been slung to the vault,
    /// enabling the "Complete Thread" feature.
    /// </summary>
    public class ThreadCompletionService
    {
        private readonly FileService _fileService;
        private readonly ObsidianSettings _settings;
        private readonly FrontmatterReader _frontmatter;

        public ThreadCompletionService(FileService fileService, ObsidianSettings settings)
        {
            _fileService = fileService;
            _settings = settings;
            _frontmatter = new FrontmatterReader();
        }

        /// <summary>
        /// Returns whether an Outlook item belongs to the requested conversation and is absent from the vault.
        /// </summary>
        internal static bool IsMissing(string itemConversationId, string conversationId, string entryId, HashSet<string> existingEntryIds)
        {
            return string.Equals(itemConversationId, conversationId, StringComparison.Ordinal)
                && !string.IsNullOrEmpty(entryId)
                && !existingEntryIds.Contains(entryId);
        }

        /// <summary>
        /// Scans all .md files in the vault inbox path (recursively) and returns the set
        /// of entryId values found in notes whose threadId matches the given conversationId.
        /// </summary>
        internal HashSet<string> GetExistingEntryIds(string conversationId)
        {
            HashSet<string> entryIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            string inboxPath = _fileService.GetInboxPath();
            if (!Directory.Exists(inboxPath))
            {
                return entryIds;
            }

            foreach (string file in EnumerateNotes(inboxPath))
            {
                try
                {
                    string content = File.ReadAllText(file);
                    string fileThreadId = _frontmatter.ExtractThreadId(content);
                    if (fileThreadId != conversationId)
                    {
                        continue;
                    }

                    string entryId = _frontmatter.ExtractEntryId(content);
                    if (!string.IsNullOrEmpty(entryId))
                    {
                        entryIds.Add(entryId);
                    }
                }
                catch (System.Exception)
                {
                    // Skip files that cannot be read
                }
            }

            return entryIds;
        }

        /// <summary>
        /// Lists the .md files under <paramref name="root"/> one folder at a time, so a folder that cannot
        /// be read (permissions, a path that is too long, a sync client holding it) is skipped instead of
        /// failing the whole scan, which Directory.GetFiles(..., AllDirectories) does.
        /// </summary>
        private static IEnumerable<string> EnumerateNotes(string root)
        {
            Stack<string> pending = new Stack<string>();
            pending.Push(root);
            while (pending.Count > 0)
            {
                string dir = pending.Pop();
                string[] files = new string[0];
                string[] subdirs = new string[0];
                try
                {
                    files = Directory.GetFiles(dir, "*.md");
                    subdirs = Directory.GetDirectories(dir);
                }
                catch (System.Exception ex) when (ex is IOException || ex is UnauthorizedAccessException)
                {
                    SlingMD.Outlook.Helpers.Logger.Instance.Warning($"ThreadCompletionService: skipping unreadable folder '{dir}': {ex.Message}");
                }

                foreach (string file in files)
                {
                    yield return file;
                }

                foreach (string sub in subdirs)
                {
                    pending.Push(sub);
                }
            }
        }
    }
}
