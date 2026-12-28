using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Net;
using System.Text;
using System.Text.RegularExpressions;
using SlingMD.Outlook.Helpers;

namespace SlingMD.Outlook.Services.Formatting
{
    /// <summary>
    /// Converts the visible, commonly-used portions of an Outlook HTML body to Markdown.
    /// This intentionally avoids a third-party HTML parser because Outlook bodies can contain
    /// malformed email markup. Unsupported markup is removed while its readable text is retained.
    /// </summary>
    internal static class HtmlToMarkdownConverter
    {
        /// <summary>
        /// Upper bound for any single regex match (the clock restarts for each match inside a Replace). Several of the patterns are lazy (<c>.*?</c>) and, on
        /// malformed markup with many unclosed tags, go quadratic: 5,000 repeats of an unclosed
        /// <c>&lt;a href=x&gt;</c> took 17 s and the same of <c>&lt;blockquote&gt;</c> over 40 s on the UI thread.
        /// Real mail finishes in milliseconds, so one second is generous. <see cref="TotalBudget"/> caps the
        /// whole conversion, so a body made of many slow-but-not-timing-out matches cannot add up.
        /// </summary>
        private static readonly TimeSpan MatchTimeout = TimeSpan.FromSeconds(1);

        /// <summary>
        /// Upper bound for one whole <see cref="Convert(string, string)"/> call. It is checked between passes
        /// and for every match a pass makes, so a conversion stops about one <see cref="MatchTimeout"/> after
        /// the budget is spent at the latest, then falls back like a single timeout does.
        /// </summary>
        internal static readonly TimeSpan TotalBudget = TimeSpan.FromSeconds(5);

        [ThreadStatic] private static Stopwatch _elapsed;
        [ThreadStatic] private static TimeSpan _limit;

        private const RegexOptions HtmlOptions = RegexOptions.IgnoreCase | RegexOptions.Singleline;
        private static readonly Regex CommentRegex = new Regex(@"<!--.*?-->", HtmlOptions, MatchTimeout);
        private static readonly Regex NonContentElementRegex = new Regex(
            @"<(head|style|script|noscript|template)\b[^>]*>.*?</\1\s*>",
            HtmlOptions, MatchTimeout);
        private static readonly Regex BodyRegex = new Regex(
            @"<body\b[^>]*>(.*?)</body\s*>",
            HtmlOptions, MatchTimeout);
        private static readonly Regex ImageRegex = new Regex(
            @"<img\b[^>]*?/?>",
            HtmlOptions, MatchTimeout);
        private static readonly Regex AnchorRegex = new Regex(
            @"<a\b[^>]*?\bhref\s*=\s*(?:(?:""([^""]*)"")|(?:'([^']*)')|([^\s>]+))[^>]*>(.*?)</a\s*>",
            HtmlOptions, MatchTimeout);
        private static readonly Regex HeadingRegex = new Regex(
            @"<h([1-6])\b[^>]*>(.*?)</h\1\s*>",
            HtmlOptions, MatchTimeout);
        private static readonly Regex ListItemRegex = new Regex(
            @"<li\b[^>]*>(.*?)</li\s*>",
            HtmlOptions, MatchTimeout);
        private static readonly Regex BlockquoteRegex = new Regex(
            @"<blockquote\b[^>]*>(.*?)</blockquote\s*>",
            HtmlOptions, MatchTimeout);
        private static readonly Regex LineBreakRegex = new Regex(
            @"<br\b[^>]*/?>",
            HtmlOptions, MatchTimeout);
        private static readonly Regex HorizontalRuleRegex = new Regex(
            @"<hr\b[^>]*/?>",
            HtmlOptions, MatchTimeout);
        // td/th are listed for tables the table pass couldn't parse (unclosed markup), so their
        // cells still don't run together.
        private static readonly Regex BlockOpeningRegex = new Regex(
            @"<(?:p|div|section|article|header|footer|address|figure|figcaption|table|thead|tbody|tfoot|tr|td|th|ul|ol)\b[^>]*>",
            HtmlOptions, MatchTimeout);
        private static readonly Regex BlockClosingRegex = new Regex(
            @"</(?:p|div|section|article|header|footer|address|figure|figcaption|table|thead|tbody|tfoot|tr|td|th|ul|ol)\s*>",
            HtmlOptions, MatchTimeout);
        // Innermost table first: the body may not contain another <table>.
        private static readonly Regex InnermostTableRegex = new Regex(
            @"<table\b[^>]*>((?:(?!<table\b).)*?)</table\s*>",
            HtmlOptions, MatchTimeout);
        private static readonly Regex TableRowRegex = new Regex(
            @"<tr\b[^>]*>(.*?)</tr\s*>",
            HtmlOptions, MatchTimeout);
        private static readonly Regex TableCellRegex = new Regex(
            @"<t([dh])\b[^>]*>(.*?)</t[dh]\s*>",
            HtmlOptions, MatchTimeout);
        private static readonly Regex SafeLinksRegex = new Regex(
            @"^https?://[^/?#]*\.safelinks\.protection\.outlook\.com/[^?#]*\?(?:[^#]*?&)?url=([^&#]+)",
            RegexOptions.IgnoreCase, MatchTimeout);
        private static readonly Regex StrongRegex = new Regex(
            @"<(?:strong|b)\b[^>]*>(.*?)</(?:strong|b)\s*>",
            HtmlOptions, MatchTimeout);
        private static readonly Regex EmphasisRegex = new Regex(
            @"<(?:em|i)\b[^>]*>(.*?)</(?:em|i)\s*>",
            HtmlOptions, MatchTimeout);
        private static readonly Regex AttributeRegex = new Regex(
            @"(?<![A-Za-z0-9_-])(?<name>[A-Za-z_:][A-Za-z0-9_.:-]*)\s*=\s*(?:(?:""(?<double>[^""]*)"")|(?:'(?<single>[^']*)')|(?<unquoted>[^\s>]+))",
            HtmlOptions, MatchTimeout);
        private static readonly Regex TagRegex = new Regex(@"<[^>]*>", HtmlOptions, MatchTimeout);
        private static readonly Regex RepeatedBlankLineRegex = new Regex(@"\n{3,}", RegexOptions.None, MatchTimeout);
        private static readonly Regex TrailingWhitespaceRegex = new Regex(@"[ \t]+\n", RegexOptions.None, MatchTimeout);
        private static readonly Regex RepeatedHorizontalWhitespaceRegex = new Regex(@"[ \t]{2,}", RegexOptions.None, MatchTimeout);

        /// <summary>
        /// Converts an HTML email body to Markdown. Plain text is returned when HTML is absent or
        /// contains no readable content after cleanup.
        /// </summary>
        public static string Convert(string html, string plainTextFallback)
        {
            return Convert(html, plainTextFallback, TotalBudget);
        }

        internal static string Convert(string html, string plainTextFallback, TimeSpan budget)
        {
            if (string.IsNullOrWhiteSpace(html))
            {
                return plainTextFallback ?? string.Empty;
            }

            // Inside a BeginBudget scope the caller's clock keeps running, so several conversions of one
            // message (a reply and its quoted history) share one budget.
            using (_elapsed == null ? BeginBudget(budget) : null)
            {
                string markdown;
                try
                {
                    markdown = ConvertHtml(html);
                }
                catch (RegexMatchTimeoutException)
                {
                    // Pathological markup: keep the plain-text body if there is one, else strip tags without regexes.
                    Logger.Instance.Warning("HtmlToMarkdownConverter: a pattern or the overall time budget timed out on malformed HTML, using a plain-text fallback.");
                    return string.IsNullOrWhiteSpace(plainTextFallback) ? StripTagsLinear(html) : plainTextFallback;
                }

                return string.IsNullOrWhiteSpace(markdown)
                    ? (plainTextFallback ?? string.Empty)
                    : markdown;
            }
        }

        /// <summary>
        /// Starts one overall budget for every <see cref="Convert(string, string)"/> call made on this thread
        /// until the returned scope is disposed (nested scopes join the outer one).
        /// </summary>
        internal static IDisposable BeginBudget()
        {
            return _elapsed == null ? BeginBudget(TotalBudget) : null;
        }

        internal static IDisposable BeginBudget(TimeSpan budget)
        {
            BudgetScope scope = new BudgetScope(_elapsed, _limit);
            _elapsed = Stopwatch.StartNew();
            _limit = budget;
            return scope;
        }

        private sealed class BudgetScope : IDisposable
        {
            private readonly Stopwatch _previousElapsed;
            private readonly TimeSpan _previousLimit;

            public BudgetScope(Stopwatch previousElapsed, TimeSpan previousLimit)
            {
                _previousElapsed = previousElapsed;
                _previousLimit = previousLimit;
            }

            public void Dispose()
            {
                _elapsed = _previousElapsed;
                _limit = _previousLimit;
            }
        }

        /// <summary>Throws once the running conversion has used up its overall budget (no-op outside one).</summary>
        private static void CheckBudget()
        {
            if (_elapsed != null && _elapsed.Elapsed > _limit)
            {
                throw new RegexMatchTimeoutException("HTML conversion exceeded its overall time budget.");
            }
        }

        private static string Replace(Regex regex, string input, MatchEvaluator evaluator)
        {
            CheckBudget();
            return regex.Replace(input, match =>
            {
                CheckBudget();
                return evaluator(match);
            });
        }

        private static string Replace(Regex regex, string input, string replacement)
        {
            return Replace(regex, input, match => replacement);
        }

        private static IEnumerable<Match> MatchesWithin(Regex regex, string input)
        {
            CheckBudget();
            foreach (Match match in regex.Matches(input))
            {
                CheckBudget();
                yield return match;
            }
        }

        /// <summary>Removes <c>&lt;...&gt;</c> runs in one pass; an unclosed '&lt;' keeps the rest as text.</summary>
        internal static string StripTagsLinear(string html)
        {
            System.Text.StringBuilder text = new System.Text.StringBuilder(html.Length);
            int i = 0;
            while (i < html.Length)
            {
                if (html[i] == '<')
                {
                    int close = html.IndexOf('>', i);
                    if (close >= 0)
                    {
                        // Block-level tags become line breaks so paragraphs do not run together.
                        string tag = html.Substring(i + 1, Math.Min(close - i - 1, 6)).TrimStart('/').ToLowerInvariant();
                        if (tag.StartsWith("p") || tag.StartsWith("div") || tag.StartsWith("br") || tag.StartsWith("li") || tag.StartsWith("tr") || tag.StartsWith("h"))
                        {
                            text.Append('\n');
                        }

                        i = close + 1;
                        continue;
                    }

                    text.Append(html, i, html.Length - i);
                    break;
                }

                text.Append(html[i]);
                i++;
            }

            return System.Net.WebUtility.HtmlDecode(text.ToString()).Trim();
        }

        private static string ConvertHtml(string html)
        {
            string content = html.Replace("\r\n", "\n").Replace("\r", "\n");
            content = Replace(CommentRegex, content, string.Empty);
            content = Replace(NonContentElementRegex, content, string.Empty);

            CheckBudget();
            Match bodyMatch = BodyRegex.Match(content);
            if (bodyMatch.Success)
            {
                content = bodyMatch.Groups[1].Value;
            }

            content = Replace(HorizontalRuleRegex, content, "\n\n---\n\n");
            content = Replace(LineBreakRegex, content, "\n");
            content = Replace(ImageRegex, content, match => ConvertImage(match.Value));
            content = Replace(AnchorRegex, content, match => ConvertAnchor(match));
            content = Replace(HeadingRegex, content, match => ConvertHeading(match));
            content = Replace(ListItemRegex, content, match => "\n- " + StripTags(ConvertInlineMarkup(match.Groups[1].Value)).Trim());
            content = Replace(BlockquoteRegex, content, match => ConvertBlockquote(match.Groups[1].Value));
            content = ConvertInlineMarkup(content);
            content = ConvertTables(content);
            content = Replace(BlockOpeningRegex, content, "\n\n");
            content = Replace(BlockClosingRegex, content, "\n\n");
            content = StripTags(content);
            content = WebUtility.HtmlDecode(content);

            return CleanWhitespace(content);
        }

        private static string ConvertHeading(Match match)
        {
            int level = int.Parse(match.Groups[1].Value);
            string headingText = StripTags(ConvertInlineMarkup(match.Groups[2].Value)).Trim();
            return "\n\n" + new string('#', level) + " " + headingText + "\n\n";
        }

        private static string ConvertInlineMarkup(string value)
        {
            string result = Replace(StrongRegex, value, match => "**" + StripTags(match.Groups[1].Value).Trim() + "**");
            result = Replace(EmphasisRegex, result, match => "*" + StripTags(match.Groups[1].Value).Trim() + "*");
            return result;
        }

        private static string ConvertAnchor(Match match)
        {
            string href = FirstNonEmpty(match.Groups[1].Value, match.Groups[2].Value, match.Groups[3].Value);
            string linkText = StripTags(match.Groups[4].Value).Trim();
            href = UnwrapSafeLink(WebUtility.HtmlDecode(href ?? string.Empty).Trim());

            if (string.IsNullOrEmpty(href))
            {
                return linkText;
            }

            // Outlook often shows the wrapped address as the link text as well. A link whose text is
            // its own address is written as the bare address, which Obsidian links by itself.
            // (Entities are decoded by the final pass, so text is only decoded here to compare it.)
            string decodedText = UnwrapSafeLink(WebUtility.HtmlDecode(linkText));
            if (string.IsNullOrEmpty(linkText) || string.Equals(decodedText, href, StringComparison.OrdinalIgnoreCase))
            {
                return href;
            }

            return "[" + linkText + "](" + href + ")";
        }

        /// <summary>
        /// Returns the original address behind a Microsoft Defender Safe Links URL
        /// (<c>https://*.safelinks.protection.outlook.com/?url=...</c>), or <paramref name="url"/> unchanged.
        /// </summary>
        internal static string UnwrapSafeLink(string url)
        {
            if (string.IsNullOrEmpty(url))
            {
                return url;
            }

            Match match;
            try
            {
                match = SafeLinksRegex.Match(url);
            }
            catch (RegexMatchTimeoutException)
            {
                return url;
            }

            if (!match.Success)
            {
                return url;
            }

            string target = Uri.UnescapeDataString(match.Groups[1].Value);
            return Uri.IsWellFormedUriString(target, UriKind.Absolute) ? target : url;
        }

        /// <summary>
        /// Converts tables, innermost first. A table whose rows all have the same number (two or more)
        /// of single-line cells becomes a Markdown pipe table with the first row as its header. Anything
        /// else is layout (signatures, newsletters, Outlook's own wrappers): each row's single-line cells
        /// are joined with spaces, and cells with several lines become their own paragraphs.
        /// </summary>
        private static string ConvertTables(string content)
        {
            string previous;
            do
            {
                previous = content;
                CheckBudget();
                content = Replace(InnermostTableRegex, content, match => ConvertTable(match.Groups[1].Value));
            }
            while (content != previous);

            return content;
        }

        private static string ConvertTable(string tableHtml)
        {
            List<List<string>> rows = new List<List<string>>();
            bool hasHeaderCells = false;
            foreach (Match rowMatch in MatchesWithin(TableRowRegex, tableHtml))
            {
                List<string> cells = new List<string>();
                foreach (Match cellMatch in MatchesWithin(TableCellRegex, rowMatch.Groups[1].Value))
                {
                    hasHeaderCells |= string.Equals(cellMatch.Groups[1].Value, "h", StringComparison.OrdinalIgnoreCase);
                    cells.Add(ConvertCell(cellMatch.Groups[2].Value));
                }

                if (cells.Any(cell => cell.Length > 0))
                {
                    rows.Add(cells);
                }
            }

            if (rows.Count == 0)
            {
                // Not a parsable table: keep its text for the block pass.
                return "\n\n" + tableHtml + "\n\n";
            }

            int columns = rows[0].Count;
            bool isDataTable = columns >= 2
                && (rows.Count >= 2 || hasHeaderCells)
                && rows.All(row => row.Count == columns && row.All(cell => cell.IndexOf('\n') < 0));

            StringBuilder result = new StringBuilder("\n\n");
            if (isDataTable)
            {
                result.Append(PipeRow(rows[0]));
                result.Append("|").Append(string.Concat(Enumerable.Repeat(" --- |", columns))).Append('\n');
                foreach (List<string> row in rows.Skip(1))
                {
                    result.Append(PipeRow(row));
                }
            }
            else
            {
                foreach (List<string> row in rows)
                {
                    List<string> cells = row.Where(cell => cell.Length > 0).ToList();
                    if (cells.All(cell => cell.IndexOf('\n') < 0))
                    {
                        result.Append(string.Join(" ", cells)).Append('\n');
                    }
                    else
                    {
                        result.Append("\n").Append(string.Join("\n\n", cells)).Append("\n\n");
                    }
                }
            }

            return result.Append('\n').ToString();
        }

        private static string ConvertCell(string cellHtml)
        {
            // Entities are decoded by the final pass; non-breaking spaces are turned into spaces here
            // so spacer cells (&nbsp;) count as empty.
            string text = Replace(BlockOpeningRegex, cellHtml, "\n\n");
            text = Replace(BlockClosingRegex, text, "\n\n");
            text = Regex.Replace(StripTags(text), "&nbsp;|&#160;|&#xa0;", " ", RegexOptions.IgnoreCase, MatchTimeout);
            return CleanWhitespace(text);
        }

        private static string PipeRow(List<string> cells)
        {
            return "| " + string.Join(" | ", cells.Select(cell => cell.Replace("|", "\\|"))) + " |\n";
        }

        private static string ConvertImage(string imageTag)
        {
            string source = GetAttribute(imageTag, "src");
            if (string.IsNullOrWhiteSpace(source))
            {
                return string.Empty;
            }

            string width = GetAttribute(imageTag, "width");
            string height = GetAttribute(imageTag, "height");
            string style = GetAttribute(imageTag, "style") ?? string.Empty;
            if (IsPixelDimension(width) || IsPixelDimension(height) || HasTrackingSource(source))
            {
                return string.Empty;
            }

            if (Regex.IsMatch(style, @"(?:width|height)\s*:\s*1(?:px)?(?:\s|;|$)", RegexOptions.IgnoreCase, MatchTimeout))
            {
                return string.Empty;
            }

            string alt = GetAttribute(imageTag, "alt") ?? string.Empty;
            return "\n\n![" + WebUtility.HtmlDecode(alt).Trim() + "](" + WebUtility.HtmlDecode(source).Trim() + ")\n\n";
        }

        private static string ConvertBlockquote(string value)
        {
            string text = CleanWhitespace(WebUtility.HtmlDecode(StripTags(ConvertInlineMarkup(value))));
            if (string.IsNullOrEmpty(text))
            {
                return string.Empty;
            }

            StringBuilder result = new StringBuilder("\n\n");
            string[] lines = text.Split(new[] { '\n' }, StringSplitOptions.None);
            foreach (string line in lines)
            {
                result.Append("> ").Append(line.Trim()).Append('\n');
            }

            result.Append('\n');
            return result.ToString();
        }

        private static string GetAttribute(string tag, string name)
        {
            foreach (Match match in MatchesWithin(AttributeRegex, tag))
            {
                if (string.Equals(match.Groups["name"].Value, name, StringComparison.OrdinalIgnoreCase))
                {
                    return FirstNonEmpty(
                        match.Groups["double"].Value,
                        match.Groups["single"].Value,
                        match.Groups["unquoted"].Value);
                }
            }

            return null;
        }

        private static bool IsPixelDimension(string dimension)
        {
            if (string.IsNullOrWhiteSpace(dimension))
            {
                return false;
            }

            string normalized = dimension.Trim().ToLowerInvariant();
            return normalized == "1" || normalized == "1px";
        }

        private static bool HasTrackingSource(string source)
        {
            return source.IndexOf("/p.gif", StringComparison.OrdinalIgnoreCase) >= 0
                || source.IndexOf("/open?", StringComparison.OrdinalIgnoreCase) >= 0
                || source.IndexOf("tracking", StringComparison.OrdinalIgnoreCase) >= 0;
        }

        private static string StripTags(string value)
        {
            return string.IsNullOrEmpty(value) ? string.Empty : Replace(TagRegex, value, string.Empty);
        }

        private static string CleanWhitespace(string value)
        {
            string result = value.Replace('\u00A0', ' ');
            result = Replace(TrailingWhitespaceRegex, result, "\n");
            result = Replace(RepeatedHorizontalWhitespaceRegex, result, " ");
            result = Replace(RepeatedBlankLineRegex, result, "\n\n");
            return result.Trim();
        }

        private static string FirstNonEmpty(params string[] values)
        {
            foreach (string value in values)
            {
                if (!string.IsNullOrEmpty(value))
                {
                    return value;
                }
            }

            return string.Empty;
        }
    }
}
