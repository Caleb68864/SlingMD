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

            string[] files = Directory.GetFiles(inboxPath, "*.md", SearchOption.AllDirectories);
            foreach (string file in files)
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
    }
}
