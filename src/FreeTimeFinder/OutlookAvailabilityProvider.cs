using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using FreeTime.Core;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace FreeTimeFinder
{
    public sealed class PersonInfo
    {
        public string Query;
        public string DisplayName;
        public string Smtp;
        public bool Resolved;
        /// <summary>What to hand to Outlook when reading free/busy.</summary>
        public string Lookup => string.IsNullOrEmpty(Smtp) ? DisplayName : Smtp;
        public override string ToString() =>
            Resolved
                ? DisplayName + (string.IsNullOrEmpty(Smtp) ? "" : "  (" + Smtp + ")")
                : "Not found: " + Query;
    }

    /// <summary>Reads free/busy through the user's own Outlook profile (no app registration).</summary>
    public sealed class OutlookAvailabilityProvider : IAvailabilityProvider
    {
        private const int SlotMinutes = 15;
        private readonly Outlook.Application _app;

        public OutlookAvailabilityProvider(Outlook.Application app) { _app = app; }

        /// <summary>Raised before each person is looked up, so the UI can show progress.</summary>
        public event Action<string> Progress;

        public IList<AttendeeAvailability> GetAvailability(IEnumerable<string> namesOrAddresses, DateTime start, DateTime end)
        {
            var results = new List<AttendeeAvailability>();
            var ns = _app.Session;
            try
            {
                foreach (var name in namesOrAddresses)
                {
                    Progress?.Invoke(name);
                    results.Add(Read(ns, name, start, end));
                }
            }
            finally { Release(ns); }
            return results;
        }

        public PersonInfo Resolve(string text)
        {
            var ns = _app.Session;
            Outlook.Recipient r = null;
            try
            {
                r = ns.CreateRecipient(text);
                var p = new PersonInfo { Query = text, DisplayName = text };
                if (r.Resolve()) FillFrom(p, r);
                return p;
            }
            finally { Release(r); Release(ns); }
        }

        /// <summary>Opens Outlook's own address book picker (includes the GAL).</summary>
        public IList<PersonInfo> PickFromAddressBook()
        {
            var list = new List<PersonInfo>();
            var ns = _app.Session;
            Outlook.SelectNamesDialog dlg = null;
            try
            {
                dlg = ns.GetSelectNamesDialog();
                dlg.AllowMultipleSelection = true;
                dlg.NumberOfRecipientSelectors = Outlook.OlRecipientSelectors.olShowNone;
                dlg.Caption = "Select people";
                if (!dlg.Display()) return list;
                var recipients = dlg.Recipients;
                foreach (Outlook.Recipient r in recipients)
                {
                    var p = new PersonInfo { Query = r.Name, DisplayName = r.Name };
                    if (r.Resolved) FillFrom(p, r);
                    list.Add(p);
                    Release(r);
                }
                Release(recipients);
                return list;
            }
            finally { Release(dlg); Release(ns); }
        }

        public string CurrentUserSmtp()
        {
            var ns = _app.Session;
            Outlook.Recipient me = null;
            try { me = ns.CurrentUser; var p = new PersonInfo(); FillFrom(p, me); return p.Smtp; }
            finally { Release(me); Release(ns); }
        }

        private static void FillFrom(PersonInfo p, Outlook.Recipient r)
        {
            p.Resolved = true;
            if (!string.IsNullOrEmpty(r.Name)) p.DisplayName = r.Name;
            Outlook.AddressEntry ae = null;
            try { ae = r.AddressEntry; p.Smtp = SmtpOf(ae); }
            catch (COMException) { }
            finally { Release(ae); }
        }

        private static string SmtpOf(Outlook.AddressEntry ae)
        {
            if (ae == null) return null;
            try
            {
                if (ae.AddressEntryUserType == Outlook.OlAddressEntryUserType.olSmtpAddressEntry) return ae.Address;
                var user = ae.GetExchangeUser();
                if (user != null) { try { return user.PrimarySmtpAddress; } finally { Release(user); } }
                return ae.PropertyAccessor.GetProperty("http://schemas.microsoft.com/mapi/proptag/0x39FE001E") as string;
            }
            catch (COMException) { return null; }
        }

        public string CurrentUserName()
        {
            var ns = _app.Session;
            Outlook.Recipient me = null;
            try { me = ns.CurrentUser; return me.Name; }
            finally { Release(me); Release(ns); }
        }

        private static AttendeeAvailability Read(Outlook.NameSpace ns, string name, DateTime start, DateTime end)
        {
            var result = new AttendeeAvailability { Name = name };
            Outlook.Recipient recipient = null;
            try
            {
                bool self = string.Equals(name, "me", StringComparison.OrdinalIgnoreCase);
                recipient = self ? ns.CurrentUser : ns.CreateRecipient(name);
                if (!self && !recipient.Resolve())
                {
                    result.Error = "name not found";
                    return result;
                }
                if (!string.IsNullOrEmpty(recipient.Name)) result.Name = recipient.Name;

                // FreeBusy returns one digit per slot, beginning at midnight of the start date.
                var origin = start.Date;
                string data = recipient.FreeBusy(origin, SlotMinutes, true);
                if (string.IsNullOrEmpty(data))
                {
                    result.Error = "free/busy isn't available";
                    return result;
                }
                result.Intervals.AddRange(FreeBusyParser.Parse(data, origin, SlotMinutes));
                var covered = origin.AddMinutes((double)data.Length * SlotMinutes);
                if (covered < end)
                    result.Warning = "free/busy is only published through " + covered.ToString("MMM d");
            }
            catch (COMException ex)
            {
                result.Error = "couldn't read free/busy (" + ex.Message.Trim() + ")";
            }
            finally { Release(recipient); }
            return result;
        }

        private static void Release(object com)
        {
            if (com != null && Marshal.IsComObject(com)) Marshal.ReleaseComObject(com);
        }
    }
}
