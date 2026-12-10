using System;
using System.Collections.Generic;

namespace FreeTime.Core
{
    /// <summary>Source of free/busy data. Classic Outlook implements it today; Graph/EWS could later.</summary>
    public interface IAvailabilityProvider
    {
        /// <summary>Reads availability for each name or address between <paramref name="start"/> and <paramref name="end"/>.</summary>
        IList<AttendeeAvailability> GetAvailability(IEnumerable<string> namesOrAddresses, DateTime start, DateTime end);
    }
}
