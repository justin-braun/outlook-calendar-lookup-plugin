using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Net;
using System.Text;

namespace FreeTime.Core
{
    public enum SlotLayout { ByDay, OnePerLine }

    public static class SlotFormatter
    {
        private static readonly CultureInfo Us = CultureInfo.GetCultureInfo("en-US");

        public static string ToText(IEnumerable<TimeSlot> slots, SlotLayout layout, string timeZoneLabel)
        {
            var list = slots.OrderBy(s => s.Start).ToList();
            if (list.Count == 0) return "No times found when everyone is free.";
            var sb = new StringBuilder();
            sb.AppendLine(Header(timeZoneLabel));
            foreach (var line in Lines(list, layout))
                sb.AppendLine((layout == SlotLayout.OnePerLine ? "- " : "") + line.Day + (layout == SlotLayout.ByDay ? ": " : ", ") + line.Times);
            return sb.ToString().TrimEnd();
        }

        public static string ToHtml(IEnumerable<TimeSlot> slots, SlotLayout layout, string timeZoneLabel)
        {
            var list = slots.OrderBy(s => s.Start).ToList();
            if (list.Count == 0) return "<p>No times found when everyone is free.</p>";
            var sb = new StringBuilder();
            sb.Append("<p>").Append(WebUtility.HtmlEncode(Header(timeZoneLabel))).Append("</p>");
            if (layout == SlotLayout.OnePerLine)
            {
                sb.Append("<ul>");
                foreach (var l in Lines(list, layout))
                    sb.Append("<li>").Append(WebUtility.HtmlEncode(l.Day + ", " + l.Times)).Append("</li>");
                sb.Append("</ul>");
            }
            else
            {
                foreach (var l in Lines(list, layout))
                    sb.Append("<div><b>").Append(WebUtility.HtmlEncode(l.Day)).Append(":</b> ")
                      .Append(WebUtility.HtmlEncode(l.Times)).Append("</div>");
            }
            return sb.ToString();
        }

        private static string Header(string tz) =>
            string.IsNullOrWhiteSpace(tz)
                ? "Here are times when we're available:"
                : "Here are times when we're available (" + tz + "):";

        private sealed class Line { public string Day; public string Times; }

        private static IEnumerable<Line> Lines(List<TimeSlot> slots, SlotLayout layout)
        {
            if (layout == SlotLayout.OnePerLine)
                return slots.Select(s => new Line { Day = s.Start.ToString("ddd, MMM d", Us), Times = Range(s) });
            return slots.GroupBy(s => s.Start.Date).Select(g => new Line
            {
                Day = g.Key.ToString("ddd, MMM d", Us),
                Times = string.Join(", ", Merge(g).Select(Range))
            });
        }

        /// <summary>Joins slots that touch or overlap into one continuous window.</summary>
        public static List<TimeSlot> Merge(IEnumerable<TimeSlot> slots)
        {
            var result = new List<TimeSlot>();
            foreach (var s in slots.OrderBy(x => x.Start))
            {
                if (result.Count > 0 && s.Start <= result[result.Count - 1].End)
                {
                    var last = result[result.Count - 1];
                    if (s.End > last.End) result[result.Count - 1] = new TimeSlot(last.Start, s.End);
                }
                else result.Add(s);
            }
            return result;
        }

        /// <summary>"9:00-10:00 AM" when both ends share AM/PM, otherwise "11:00 AM-12:00 PM".</summary>
        public static string Range(TimeSlot s)
        {
            string a = s.Start.ToString("h:mm tt", Us), b = s.End.ToString("h:mm tt", Us);
            bool sameHalf = a.Substring(a.Length - 2) == b.Substring(b.Length - 2);
            return (sameHalf ? a.Substring(0, a.Length - 3) : a) + "-" + b;
        }
    }
}
