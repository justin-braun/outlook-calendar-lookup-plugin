using System;
using System.Collections.Generic;

namespace FreeTime.Core
{
    public static class FreeBusyParser
    {
        /// <summary>
        /// Converts Outlook's free/busy string (one digit per slot: 0 free, 1 tentative, 2 busy,
        /// 3 out of office, 4 working elsewhere) into merged non-free intervals.
        /// Working elsewhere counts as available.
        /// </summary>
        public static List<BusyInterval> Parse(string data, DateTime start, int slotMinutes)
        {
            var result = new List<BusyInterval>();
            if (string.IsNullOrEmpty(data)) return result;

            BusyKind? runKind = null;
            int runStart = 0;
            for (int i = 0; i <= data.Length; i++)
            {
                BusyKind? kind = i < data.Length ? Classify(data[i]) : null;
                if (kind == runKind) continue;
                if (runKind.HasValue)
                    result.Add(new BusyInterval(start.AddMinutes((double)runStart * slotMinutes),
                                                start.AddMinutes((double)i * slotMinutes), runKind.Value));
                runKind = kind;
                runStart = i;
            }
            return result;
        }

        private static BusyKind? Classify(char c)
        {
            switch (c)
            {
                case '1': return BusyKind.Tentative;
                case '2': return BusyKind.Busy;
                case '3': return BusyKind.OutOfOffice;
                default: return null; // '0', '4' and anything unknown are treated as free
            }
        }
    }
}
