using System;
using System.Collections.Generic;
using Microsoft.Office.Interop.Outlook;

namespace SlingMD.Outlook.Services
{
    /// <summary>Outlook folder search operations for ThreadCompletionService.</summary>
    public static class ThreadCompletionServiceOutlookExtensions
    {
        /// <summary>
        /// Finds emails in a conversation that have not yet been slung to the vault.
        /// Searches the provided folder and the Sent Items folder for all emails matching
        /// the given conversationId, then filters out those already in the vault.
        /// </summary>
        /// <param name="conversationId">The conversation ID computed by ConversationIdReader.GetConversationId.</param>
        /// <param name="searchFolder">The folder to search (typically Inbox).</param>
        /// <param name="getConversationId">Delegate that returns the conversation ID for a given mail item.
        /// Must produce IDs comparable to <paramref name="conversationId"/> — normally
        /// <c>ConversationIdReader.GetConversationId</c>.</param>
        /// <returns>List of MailItems in the same thread that are not yet present in the vault.</returns>
        public static List<MailItem> FindMissingEmails(this ThreadCompletionService service,
            string conversationId,
            MAPIFolder searchFolder,
            Func<MailItem, string> getConversationId)
        {
            if (getConversationId == null) throw new ArgumentNullException(nameof(getConversationId));

            HashSet<string> existingEntryIds = service.GetExistingEntryIds(conversationId);
            List<MailItem> missingEmails = new List<MailItem>();

            CollectMissingFromFolder(searchFolder, conversationId, existingEntryIds, missingEmails, getConversationId);

            try
            {
                MAPIFolder sentItems = searchFolder.Session.GetDefaultFolder(OlDefaultFolders.olFolderSentMail);
                CollectMissingFromFolder(sentItems, conversationId, existingEntryIds, missingEmails, getConversationId);
            }
            catch (System.Exception)
            {
                // If Sent Items is inaccessible, skip it silently
            }

            return missingEmails;
        }

        /// <summary>
        /// Collects emails from a folder whose conversation ID matches and whose EntryID
        /// is not already present in the vault. Items whose conversation ID differs from
        /// <paramref name="conversationId"/> are skipped — this is the per-item thread filter.
        /// </summary>
        private static void CollectMissingFromFolder(
            MAPIFolder folder,
            string conversationId,
            HashSet<string> existingEntryIds,
            List<MailItem> results,
            Func<MailItem, string> getConversationId)
        {
            if (folder == null)
            {
                return;
            }

            try
            {
                Items items = folder.Items;
                foreach (object item in items)
                {
                    MailItem mail = item as MailItem;
                    if (mail == null)
                    {
                        continue;
                    }

                    string itemConversationId;
                    try
                    {
                        itemConversationId = getConversationId(mail);
                    }
                    catch (System.Exception)
                    {
                        // Skip items whose conversation ID can't be computed
                        continue;
                    }

                    // Read EntryID (a COM call) only for items in this conversation.
                    string entryId = string.Equals(itemConversationId, conversationId, StringComparison.Ordinal) ? mail.EntryID : null;
                    if (ThreadCompletionService.IsMissing(itemConversationId, conversationId, entryId, existingEntryIds))
                    {
                        results.Add(mail);
                    }
                }
            }
            catch (System.Exception)
            {
                // Skip folders that cannot be enumerated
            }
        }

    }
}
