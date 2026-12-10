using System;
using System.Collections.Generic;
using System.Linq;

namespace FreeTime.Core
{
    public static class SlotFinder
    {
        /// <summary>All slots of the requested length where every attendee is free, within working hours.</summary>
        public static List<TimeSlot> Find(IEnumerable<AttendeeAvailability> attendees, SearchOptions options)
        {
            options.Validate();
            var blocking = attendees
                .SelectMany(a => a.Intervals)
                .Where(i => i.Kind != BusyKind.Tentative || !options.TentativeIsFree)
                .OrderBy(i => i.Start)
                .ToList();

            var duration = TimeSpan.FromMinutes(options.DurationMinutes);
            var slots = new List<TimeSlot>();

            for (var day = options.FirstDay.Date; day <= options.LastDay.Date; day = day.AddDays(1))
            {
                if (options.WeekdaysOnly && (day.DayOfWeek == DayOfWeek.Saturday || day.DayOfWeek == DayOfWeek.Sunday))
                    continue;

                var dayEnd = day + options.WorkEnd;
                var start = day + options.WorkStart;
                // Align the first candidate to the step grid.
                var stepTicks = TimeSpan.FromMinutes(options.StepMinutes).Ticks;
                var offset = (start - day).Ticks % stepTicks;
                if (offset != 0) start = start.AddTicks(stepTicks - offset);

                for (; start + duration <= dayEnd; start = start.AddMinutes(options.StepMinutes))
                {
                    if (options.NotBefore.HasValue && start < options.NotBefore.Value) continue;
                    var end = start + duration;
                    if (!blocking.Any(b => b.Start < end && b.End > start))
                        slots.Add(new TimeSlot(start, end));
                }
            }
            return slots;
        }
    }
}
