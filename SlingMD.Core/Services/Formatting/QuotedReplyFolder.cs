using System;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace SlingMD.Outlook.Services.Formatting
{
    /// <summary>
    /// Separates a reply from the quoted history underneath it (the "From: … Sent: …" block Outlook
    /// adds, Gmail and Apple Mail quotes, "-----Original Message-----", "On … wrote:") and converts
    /// the email to Markdown with that history folded into a collapsed Obsidian callout, so a thread
    /// note shows only what that message added while nothing is lost.
    /// Pure helper — no Outlook dependencies.
    /// </summary>
    internal static class QuotedReplyFolder
    {
        public const string CalloutTitle = "Earlier messages";

        /// <summary>Marker patterns rescan to the end of the body on unclosed tags ("&lt;div " repeated took minutes).</summary>
        private static readonly TimeSpan MatchTimeout = TimeSpan.FromSeconds(1);

        private const RegexOptions HtmlOptions = RegexOptions.IgnoreCase | RegexOptions.Singleline;

        private static readonly Regex[] HtmlMarkers =
        {
            // Outlook on the web / new Outlook: marker div placed right before the reply header.
            new Regex(@"<div\b[^>]*\bid\s*=\s*[""']?appendonsend\b", HtmlOptions, MatchTimeout),
            // Outlook reply/forward header, usually preceded by a separator line.
            new Regex(@"(?:<hr\b[^>]*>\s*)?<div\b[^>]*\bid\s*=\s*[""']?divRplyFwdMsg\b", HtmlOptions, MatchTimeout),
            // Outlook desktop: the thin top border above "From: … Sent: …".
            new Regex(@"<div\b[^>]*border-top\s*:\s*solid\s+#(?:E1E1E1|B5C4DF)\b[^>]*>", HtmlOptions, MatchTimeout),
            // Gmail.
            new Regex(@"<div\b[^>]*\bclass\s*=\s*[""']?[^""'>]*\bgmail_quote\b", HtmlOptions, MatchTimeout),
            // Apple Mail and others.
            new Regex(@"<blockquote\b[^>]*\btype\s*=\s*[""']?cite\b", HtmlOptions, MatchTimeout)
        };

        private static readonly Regex[] TextMarkers =
        {
            new Regex(@"^[ \t]*-{2,}[ \t]*Original Message[ \t]*-{2,}[ \t]*\r?$", RegexOptions.IgnoreCase | RegexOptions.Multiline, MatchTimeout),
            new Regex(@"^[ \t]*From:[ \t].+\r?\n[ \t]*(?:Sent|Date):[ \t]", RegexOptions.IgnoreCase | RegexOptions.Multiline, MatchTimeout),
            new Regex(@"^[ \t]*On[ \t].+wrote:[ \t]*\r?$", RegexOptions.IgnoreCase | RegexOptions.Multiline, MatchTimeout)
        };

        private static readonly Regex BodyOpenRegex = new Regex(@"<body\b[^>]*>", HtmlOptions, MatchTimeout);
        private static readonly Regex LeadingRuleRegex = new Regex(@"\A(?:\s*---\s*)+", RegexOptions.None, MatchTimeout);

        /// <summary>
        /// Converts the email to Markdown like <see cref="HtmlToMarkdownConverter.Convert"/>, but with the
        /// quoted history folded into a collapsed <c>[!quote]-</c> callout. When no quoted history is
        /// found, or nothing is left above it, the plain conversion is returned.
        /// </summary>
        /// <param name="clean">Optional; applied to the reply and to the quoted history before the history
        /// is wrapped in the callout (whose lines start with <c>&gt; </c>), so line-anchored patterns still
        /// match inside it.</param>
        public static string ConvertFolded(string html, string plainText, Func<string, string> clean = null)
        {
            // The reply and the quoted history are converted separately; one budget covers both.
            using (HtmlToMarkdownConverter.BeginBudget())
            {
                return ConvertFoldedWithinBudget(html, plainText, clean);
            }
        }

        private static string ConvertFoldedWithinBudget(string html, string plainText, Func<string, string> clean)
        {
            Func<string, string> apply = clean ?? (text => text);
            string reply;
            string quoted;
            if (!string.IsNullOrWhiteSpace(html))
            {
                int index = FindEarliest(html, HtmlMarkers, StartOfBody(html));
                if (index < 0)
                {
                    return apply(HtmlToMarkdownConverter.Convert(html, plainText));
                }

                reply = HtmlToMarkdownConverter.Convert(html.Substring(0, index), null);
                // The separator line Outlook puts above the header adds nothing inside the callout.
                quoted = HtmlToMarkdownConverter.Convert(html.Substring(index), null);
                try
                {
                    quoted = LeadingRuleRegex.Replace(quoted, string.Empty);
                }
                catch (RegexMatchTimeoutException)
                {
                    // Keep the leading rule rather than fail the sling.
                }
            }
            else
            {
                string text = plainText ?? string.Empty;
                int index = FindEarliest(text, TextMarkers, 0);
                if (index < 0)
                {
                    return apply(text);
                }

                reply = text.Substring(0, index).Trim();
                quoted = text.Substring(index).Trim();
            }

            if (string.IsNullOrWhiteSpace(reply))
            {
                return apply(HtmlToMarkdownConverter.Convert(html, plainText));
            }

            reply = apply(reply);
            quoted = apply(quoted);
            return string.IsNullOrWhiteSpace(quoted) ? reply : reply + "\n\n" + ToCollapsedCallout(quoted);
        }

        /// <summary>Wraps <paramref name="markdown"/> in a collapsed Obsidian quote callout.</summary>
        internal static string ToCollapsedCallout(string markdown)
        {
            StringBuilder callout = new StringBuilder("> [!quote]- " + CalloutTitle);
            foreach (string line in markdown.Replace("\r\n", "\n").Split('\n'))
            {
                callout.Append('\n').Append(line.Length == 0 ? ">" : "> " + line);
            }
            return callout.ToString();
        }

        private static int StartOfBody(string html)
        {
            try
            {
                Match body = BodyOpenRegex.Match(html);
                return body.Success ? body.Index + body.Length : 0;
            }
            catch (RegexMatchTimeoutException)
            {
                return 0;
            }
        }

        private static int FindEarliest(string input, Regex[] markers, int startAt)
        {
            // A marker that times out counts as not found, so the email is converted without folding.
            int earliest = -1;
            foreach (Regex marker in markers)
            {
                try
                {
                    Match match = marker.Match(input, startAt);
                    if (match.Success && (earliest < 0 || match.Index < earliest))
                    {
                        earliest = match.Index;
                    }
                }
                catch (RegexMatchTimeoutException)
                {
                }
            }

            return earliest;
        }
    }
}
