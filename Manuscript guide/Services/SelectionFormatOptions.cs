using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Globalization;

namespace Manuscript_guide.Services
{
    internal enum SelectionAlignment { Left, Center, Right, Justify }

    // Null always means "leave the existing value alone", including mixed runs.
    internal sealed partial class SelectionFormatOptions
    {
        public string LatinFont { get; set; }
        public string EastAsianFont { get; set; }
        public float? FontSize { get; set; }
        public float? LineSpacing { get; set; }
        public float? SpaceBefore { get; set; }
        public float? SpaceAfter { get; set; }
        public float? FirstLineChars { get; set; }
        public SelectionAlignment? Alignment { get; set; }
        public bool? KeepWithNext { get; set; }
        public bool? KeepTogether { get; set; }
        public bool? WidowControl { get; set; }

        internal bool HasFont => LatinFont != null || EastAsianFont != null || FontSize.HasValue;
        internal bool HasParagraph => LineSpacing.HasValue || SpaceBefore.HasValue || SpaceAfter.HasValue ||
            FirstLineChars.HasValue || Alignment.HasValue || KeepWithNext.HasValue || KeepTogether.HasValue ||
            WidowControl.HasValue;

        internal SelectionFormatOptions Copy() => (SelectionFormatOptions)MemberwiseClone();

        internal bool Matches(SelectionFormatOptions other) =>
            other != null && LatinFont == other.LatinFont && EastAsianFont == other.EastAsianFont &&
            FontSize == other.FontSize && LineSpacing == other.LineSpacing && SpaceBefore == other.SpaceBefore &&
            SpaceAfter == other.SpaceAfter && FirstLineChars == other.FirstLineChars && Alignment == other.Alignment &&
            KeepWithNext == other.KeepWithNext && KeepTogether == other.KeepTogether &&
            WidowControl == other.WidowControl;

        partial void ValidateInstalledFonts();

        private static void CheckNumber(string name, float? value, float min, float max, int subdivisions)
        {
            if (!value.HasValue) return;
            float n = value.Value;
            if (float.IsNaN(n) || n < min || n > max ||
                Math.Abs(n * subdivisions - Math.Round(n * subdivisions)) > 0.0001)
                throw new InvalidOperationException($"{name}应为 {min}–{max}，步长为 {1f / subdivisions}。");
        }

        internal void Validate()
        {
            if (!HasFont && !HasParagraph) throw new InvalidOperationException("请至少勾选一项排版设置。");
            CheckNumber("字号（磅）", FontSize, 5, 72, 2);
            CheckNumber("行距（倍）", LineSpacing, 0.5f, 5, 20);
            CheckNumber("段前间距（磅）", SpaceBefore, 0, 144, 2);
            CheckNumber("段后间距（磅）", SpaceAfter, 0, 144, 2);
            CheckNumber("首行缩进（字符）", FirstLineChars, 0, 10, 2);
            if (Alignment.HasValue && !Enum.IsDefined(typeof(SelectionAlignment), Alignment.Value))
                throw new InvalidOperationException("请选择有效的对齐方式。");
            ValidateInstalledFonts();
        }

        private static string Number(float? n) => n.Value.ToString("0.##", CultureInfo.InvariantCulture);

        internal string Describe(int paragraphs)
        {
            var lines = new List<string>();
            if (HasFont)
            {
                var items = new List<string>();
                if (LatinFont != null) items.Add("西文 " + LatinFont);
                if (EastAsianFont != null) items.Add("中文 " + EastAsianFont);
                if (FontSize.HasValue) items.Add(Number(FontSize) + " 磅");
                lines.Add("仅选中文字　" + string.Join("、", items));
            }
            if (HasParagraph)
            {
                var items = new List<string>();
                if (Alignment.HasValue)
                    items.Add(new[] { "左对齐", "居中", "右对齐", "两端对齐" }[(int)Alignment.Value]);
                if (LineSpacing.HasValue) items.Add(Number(LineSpacing) + " 倍行距");
                if (SpaceBefore.HasValue) items.Add("段前 " + Number(SpaceBefore) + " 磅");
                if (SpaceAfter.HasValue) items.Add("段后 " + Number(SpaceAfter) + " 磅");
                if (FirstLineChars.HasValue) items.Add("首行缩进 " + Number(FirstLineChars) + " 字符");
                if (KeepWithNext.HasValue) items.Add((KeepWithNext.Value ? "开启" : "关闭") + "与下段同页");
                if (KeepTogether.HasValue) items.Add((KeepTogether.Value ? "开启" : "关闭") + "段中不分页");
                if (WidowControl.HasValue) items.Add((WidowControl.Value ? "开启" : "关闭") + "孤行控制");
                lines.Add($"整段应用（{paragraphs} 段）　" + string.Join("、", items));
            }
            return string.Join(Environment.NewLine, lines);
        }
    }
}
