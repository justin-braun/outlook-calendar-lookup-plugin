using System;
using System.Linq;
using FreeTime.Core;
using Xunit;

namespace FreeTime.Core.Tests
{
    public class CoreTests
    {
        // Tue 2026-12-15
        private static readonly DateTime Tue = new DateTime(2026, 12, 15);

        private static AttendeeAvailability Person(params (int sh, int sm, int eh, int em, BusyKind k)[] busy)
        {
            var p = new AttendeeAvailability { Name = "x" };
            foreach (var b in busy)
                p.Intervals.Add(new BusyInterval(Tue.AddHours(b.sh).AddMinutes(b.sm), Tue.AddHours(b.eh).AddMinutes(b.em), b.k));
            return p;
        }

        private static SearchOptions Opts(int minutes = 60) => new SearchOptions
        {
            FirstDay = Tue, LastDay = Tue, DurationMinutes = minutes
        };

        [Fact]
        public void Parser_MergesRunsAndTreatsWorkingElsewhereAsFree()
        {
            var r = FreeBusyParser.Parse("0022220043", Tue.AddHours(9), 30);
            Assert.Equal(2, r.Count);
            Assert.Equal(BusyKind.Busy, r[0].Kind);
            Assert.Equal(Tue.AddHours(10), r[0].Start);
            Assert.Equal(Tue.AddHours(12), r[0].End);
            Assert.Equal(BusyKind.OutOfOffice, r[1].Kind);
            Assert.Equal(Tue.AddHours(13).AddMinutes(30), r[1].Start);
        }

        [Fact]
        public void Parser_EmptyInputGivesNoIntervals() =>
            Assert.Empty(FreeBusyParser.Parse("", Tue, 15));

        [Fact]
        public void Finder_AllFreeGivesWholeWorkdayOnGrid()
        {
            var slots = SlotFinder.Find(new[] { Person() }, Opts());
            Assert.Equal(Tue.AddHours(9), slots.First().Start);
            Assert.Equal(Tue.AddHours(17), slots.Last().End);
            Assert.Equal(29, slots.Count); // starts 9:00..16:00 every 15 min
        }

        [Fact]
        public void Finder_IntersectsAcrossAttendees()
        {
            var a = Person((9, 0, 11, 0, BusyKind.Busy));
            var b = Person((10, 0, 14, 0, BusyKind.Busy));
            var slots = SlotFinder.Find(new[] { a, b }, Opts());
            Assert.Equal(Tue.AddHours(14), slots.First().Start);
        }

        [Fact]
        public void Finder_BackToBackMeetingsDoNotOverlap()
        {
            var a = Person((9, 0, 10, 0, BusyKind.Busy), (11, 0, 17, 0, BusyKind.Busy));
            var slots = SlotFinder.Find(new[] { a }, Opts());
            var only = Assert.Single(slots);
            Assert.Equal(Tue.AddHours(10), only.Start);
        }

        [Fact]
        public void Finder_TentativeToggle()
        {
            var a = Person((9, 0, 17, 0, BusyKind.Tentative));
            Assert.Empty(SlotFinder.Find(new[] { a }, Opts()));
            var o = Opts(); o.TentativeIsFree = true;
            Assert.NotEmpty(SlotFinder.Find(new[] { a }, o));
        }

        [Fact]
        public void Finder_OutOfOfficeAlwaysBlocksEvenWithTentativeFree()
        {
            var a = Person((9, 0, 17, 0, BusyKind.OutOfOffice));
            var o = Opts(); o.TentativeIsFree = true;
            Assert.Empty(SlotFinder.Find(new[] { a }, o));
        }

        [Fact]
        public void Finder_SkipsWeekendsUnlessAsked()
        {
            var o = new SearchOptions { FirstDay = new DateTime(2026, 12, 19), LastDay = new DateTime(2026, 12, 20) };
            Assert.Empty(SlotFinder.Find(new[] { Person() }, o));
            o.WeekdaysOnly = false;
            Assert.NotEmpty(SlotFinder.Find(new[] { Person() }, o));
        }

        [Fact]
        public void Finder_CustomDurationAndNotBefore()
        {
            var o = Opts(90); o.NotBefore = Tue.AddHours(15);
            var slots = SlotFinder.Find(new[] { Person() }, o);
            Assert.Equal(Tue.AddHours(15), slots.First().Start);
            Assert.Equal(Tue.AddHours(16).AddMinutes(30), slots.First().End);
            Assert.Equal(Tue.AddHours(15.5), slots.Last().Start);
        }

        [Theory]
        [InlineData(10)]
        [InlineData(20)]
        [InlineData(0)]
        [InlineData(495)]
        public void Options_RejectBadDurations(int m) =>
            Assert.Throws<ArgumentException>(() => SlotFinder.Find(new[] { Person() }, Opts(m)));

        [Fact]
        public void Ranker_SpreadsAcrossDaysAndAvoidsOverlap()
        {
            var o = new SearchOptions { FirstDay = Tue, LastDay = Tue.AddDays(2), DurationMinutes = 60 };
            var all = SlotFinder.Find(new[] { Person() }, o);
            var picked = SlotRanker.Pick(all, 3);
            Assert.Equal(3, picked.Select(s => s.Start.Date).Distinct().Count());
            var many = SlotRanker.Pick(all, 20);
            for (int i = 1; i < many.Count; i++)
                Assert.True(many[i].Start >= many[i - 1].Start);
            Assert.All(many.GroupBy(s => s.Start.Date), g =>
            {
                var l = g.OrderBy(s => s.Start).ToList();
                for (int i = 1; i < l.Count; i++) Assert.True(l[i].Start >= l[i - 1].End);
            });
        }

        [Fact]
        public void Ranker_WindowsAreWholeFreeStretchesNotCappedSlots()
        {
            var o = new SearchOptions { FirstDay = Tue, LastDay = Tue.AddDays(1), DurationMinutes = 30 };
            var all = SlotFinder.Find(new[] { Person() }, o);
            var windows = SlotRanker.PickWindows(all, 8);
            Assert.Equal(2, windows.Count);
            Assert.Equal(Tue.AddHours(9), windows[0].Start);
            Assert.Equal(Tue.AddHours(17), windows[0].End);
        }

        [Fact]
        public void Ranker_WindowsRespectMaxAndSpreadAcrossDays()
        {
            var busy = Person((10, 0, 11, 0, BusyKind.Busy), (13, 0, 14, 0, BusyKind.Busy));
            var o = new SearchOptions { FirstDay = Tue, LastDay = Tue.AddDays(1), DurationMinutes = 60 };
            var windows = SlotRanker.PickWindows(SlotFinder.Find(new[] { busy }, o), 3);
            Assert.Equal(3, windows.Count);
            Assert.Equal(2, windows.Select(w => w.Start.Date).Distinct().Count());
        }

        [Fact]
        public void Ranker_PrefersMidMorning()
        {
            var picked = SlotRanker.Pick(SlotFinder.Find(new[] { Person() }, Opts()), 1);
            Assert.Equal(Tue.AddHours(10), picked[0].Start);
        }

        [Theory]
        [InlineData(9, 10, "9:00-10:00 AM")]
        [InlineData(11, 12, "11:00 AM-12:00 PM")]
        [InlineData(13, 14, "1:00-2:00 PM")]
        public void Formatter_Range(int s, int e, string expected) =>
            Assert.Equal(expected, SlotFormatter.Range(new TimeSlot(Tue.AddHours(s), Tue.AddHours(e))));

        [Fact]
        public void Formatter_ByDayAndPerLine()
        {
            var slots = new[]
            {
                new TimeSlot(Tue.AddHours(9), Tue.AddHours(10)),
                new TimeSlot(Tue.AddHours(13.5), Tue.AddHours(14.5)),
                new TimeSlot(Tue.AddDays(1).AddHours(10), Tue.AddDays(1).AddHours(11)),
            };
            var byDay = SlotFormatter.ToText(slots, SlotLayout.ByDay, "ET");
            Assert.Contains("Tue, Dec 15: 9:00-10:00 AM, 1:30-2:30 PM", byDay);
            Assert.Contains("Wed, Dec 16: 10:00-11:00 AM", byDay);
            Assert.StartsWith("Here are times when we're available (ET):", byDay);
            var per = SlotFormatter.ToText(slots, SlotLayout.OnePerLine, "ET");
            Assert.Contains("- Tue, Dec 15, 1:30-2:30 PM", per);
            var html = SlotFormatter.ToHtml(slots, SlotLayout.ByDay, "ET");
            Assert.Contains("<b>Tue, Dec 15:</b> 9:00-10:00 AM, 1:30-2:30 PM", html);
        }

        [Fact]
        public void Formatter_MergesTouchingSlotsByDay()
        {
            var slots = new[]
            {
                new TimeSlot(Tue.AddHours(10), Tue.AddHours(10.5)),
                new TimeSlot(Tue.AddHours(10.5), Tue.AddHours(11)),
                new TimeSlot(Tue.AddHours(14), Tue.AddHours(14.5)),
            };
            Assert.Contains("Tue, Dec 15: 10:00-11:00 AM, 2:00-2:30 PM", SlotFormatter.ToText(slots, SlotLayout.ByDay, "ET"));
        }

        [Fact]
        public void Formatter_EmptyMessage() =>
            Assert.Contains("No times", SlotFormatter.ToText(new TimeSlot[0], SlotLayout.ByDay, "ET"));
    }
}
