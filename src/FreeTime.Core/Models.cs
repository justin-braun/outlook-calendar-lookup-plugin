using System;
using System.Collections.Generic;

namespace FreeTime.Core
{
    public enum BusyKind { Free = 0, Tentative = 1, Busy = 2, OutOfOffice = 3, WorkingElsewhere = 4 }

    public sealed class BusyInterval
    {
        public BusyInterval(DateTime start, DateTime end, BusyKind kind)
        {
            Start = start; End = end; Kind = kind;
        }
        public DateTime Start { get; }
        public DateTime End { get; }
        public BusyKind Kind { get; }
    }

    public sealed class AttendeeAvailability
    {
        public string Name { get; set; }
        public List<BusyInterval> Intervals { get; } = new List<BusyInterval>();
        /// <summary>Null when availability was read; otherwise why it could not be.</summary>
        public string Error { get; set; }
        /// <summary>Availability was read but is incomplete (e.g. published only part of the range).</summary>
        public string Warning { get; set; }
        public bool IsAvailable => Error == null;
    }

    public sealed class TimeSlot
    {
        public TimeSlot(DateTime start, DateTime end) { Start = start; End = end; }
        public DateTime Start { get; }
        public DateTime End { get; }
    }

    public sealed class SearchOptions
    {
        /// <summary>First day to search (time of day ignored).</summary>
        public DateTime FirstDay { get; set; }
        /// <summary>Last day to search, inclusive (time of day ignored).</summary>
        public DateTime LastDay { get; set; }
        public int DurationMinutes { get; set; } = 60;
        public TimeSpan WorkStart { get; set; } = TimeSpan.FromHours(9);
        public TimeSpan WorkEnd { get; set; } = TimeSpan.FromHours(17);
        public bool WeekdaysOnly { get; set; } = true;
        public bool TentativeIsFree { get; set; }
        public int MaxSlots { get; set; } = 8;
        /// <summary>Candidate start times fall on multiples of this many minutes.</summary>
        public int StepMinutes { get; set; } = 15;
        /// <summary>Slots starting before this moment are ignored (e.g. now).</summary>
        public DateTime? NotBefore { get; set; }

        public void Validate()
        {
            if (DurationMinutes < 15 || DurationMinutes > 480 || DurationMinutes % 15 != 0)
                throw new ArgumentException("Meeting length must be 15 to 480 minutes, in 15-minute steps.");
            if (LastDay.Date < FirstDay.Date)
                throw new ArgumentException("The end date is before the start date.");
            if (WorkEnd <= WorkStart)
                throw new ArgumentException("Working hours must end after they start.");
            if (MaxSlots < 1)
                throw new ArgumentException("Max slots must be at least 1.");
            if (StepMinutes < 5)
                throw new ArgumentException("Step must be at least 5 minutes.");
        }
    }
}
