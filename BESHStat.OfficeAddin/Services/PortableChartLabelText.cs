using System.Globalization;
using System.Text;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

/// <summary>Conservative estimates for Arial at the renderer's unscaled font sizes.</summary>
internal static class PortableChartLabelText
{
    internal const int Font = 14, LineHeight = 17, Padding = 4;
    internal const int MaximumWidth = 279;

    internal sealed record Block(IReadOnlyList<string> Lines, double Width, int LineSize)
    {
        internal int Height => Lines.Count * LineSize;
    }

    internal static Block Measure(string text, int font, int lineSize, CancellationToken token, int maximumWidth = MaximumWidth)
    {
        var offsets = StringInfo.ParseCombiningCharacters(text);
        var widths = new double[offsets.Length + 1];
        var whitespace = new bool[offsets.Length];
        for (int i = 0; i < offsets.Length; i++)
        {
            token.ThrowIfCancellationRequested();
            var end = i + 1 < offsets.Length ? offsets[i + 1] : text.Length;
            var element = text.AsSpan(offsets[i], end - offsets[i]);
            whitespace[i] = char.IsWhiteSpace(element[^1]);
            double width = 0;
            foreach (var rune in element.EnumerateRunes())
            {
                var category = Rune.GetUnicodeCategory(rune);
                if (category is UnicodeCategory.NonSpacingMark or UnicodeCategory.EnclosingMark
                    or UnicodeCategory.Format) continue;
                width += rune.Value switch
                {
                    '\t' => 4,
                    >= 0x2e80 => 1.5,
                    'M' or 'W' or 'm' or 'w' or '@' or '%' => 1.05,
                    _ when Rune.IsWhiteSpace(rune) => .45,
                    _ when category == UnicodeCategory.UppercaseLetter => 1.05,
                    _ => .85
                };
            }
            widths[i + 1] = widths[i] + width * font;
        }

        var lines = new List<string>();
        double widest = 0;
        for (int start = 0; start < offsets.Length;)
        {
            token.ThrowIfCancellationRequested();
            var end = start + 1;
            var wordEnd = end;
            while (end < offsets.Length && widths[end + 1] - widths[start] <= maximumWidth)
            {
                if (whitespace[end - 1]) wordEnd = end;
                end++;
            }
            if (end < offsets.Length && wordEnd > start + 1) end = wordEnd;
            lines.Add(text[offsets[start]..(end == offsets.Length ? text.Length : offsets[end])]);
            widest = Math.Max(widest, widths[end] - widths[start]);
            start = end;
        }
        return new(lines, widest, lineSize);
    }
}
