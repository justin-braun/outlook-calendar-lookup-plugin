using System;
using System.Collections.Generic;
using System.Linq;

namespace FreeTime.Core
{
    public static class SlotRanker
    {
        /// <summary>
        /// Picks up to <paramref name="max"/> non-overlapping slots, spreading them across days
        /// (round-robin, best slot per day first), favouring mid-morning and early afternoon.
        /// Returned in chronological order.
        /// </summary>
        public static List<TimeSlot> Pick(IEnumerable<TimeSlot> candidates, int max)
        {
            var perDay = candidates
                .GroupBy(s => s.Start.Date)
                .OrderBy(g => g.Key)
                .Select(g => new Queue<TimeSlot>(g.OrderBy(Penalty).ThenBy(s => s.Start)))
                .ToList();

            var picked = new List<TimeSlot>();
            bool progress = true;
            while (picked.Count < max && progress)
            {
                progress = false;
                foreach (var queue in perDay)
                {
                    if (picked.Count >= max) break;
                    while (queue.Count > 0)
                    {
                        var next = queue.Dequeue();
                        if (picked.Any(p => p.Start < next.End && p.End > next.Start)) continue;
                        picked.Add(next);
                        progress = true;
                        break;
                    }
                }
            }
            return picked.OrderBy(s => s.Start).ToList();
        }

        /// <summary>
        /// Merges candidate start slots into continuous free windows per day, then keeps up to
        /// <paramref name="max"/> windows, taking them round-robin across days. Chronological.
        /// </summary>
        public static List<TimeSlot> PickWindows(IEnumerable<TimeSlot> candidates, int max)
        {
            var perDay = candidates
                .GroupBy(s => s.Start.Date)
                .OrderBy(g => g.Key)
                .Select(g => new Queue<TimeSlot>(SlotFormatter.Merge(g)))
                .ToList();
            var picked = new List<TimeSlot>();
            while (picked.Count < max && perDay.Any(q => q.Count > 0))
                foreach (var q in perDay)
                {
                    if (picked.Count >= max) break;
                    if (q.Count > 0) picked.Add(q.Dequeue());
                }
            return picked.OrderBy(s => s.Start).ToList();
        }

        // Lower is better: distance from the nearest preferred window (10:00-11:30, 13:30-15:30).
        private static double Penalty(TimeSlot s)
        {
            double h = s.Start.TimeOfDay.TotalHours;
            double hEnd = s.End.TimeOfDay.TotalHours;
            return Math.Min(Distance(h, hEnd, 10.0, 11.5), Distance(h, hEnd, 13.5, 15.5));
        }

        private static double Distance(double start, double end, double winStart, double winEnd)
        {
            if (start >= winStart && end <= winEnd) return 0;
            if (end <= winStart) return winStart - end + 0.01;
            if (start >= winEnd) return start - winEnd + 0.01;
            return 0.005;
        }
    }
}
