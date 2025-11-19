using System;

namespace CalendarAnalyzer.MVVM.Models
{
    public class CalendarItem
    {
        public string OutlookId { get; set; } = "";
        public string Category { get; set; } = "";
        public string Title { get; set; } = "";
        public string Date { get; set; } = "";
        public string StartTime { get; set; } = "";
        public string EndTime { get; set; } = "";
        public string Duration { get; set; } = "";
        public string DayOfWeek { get; set; } = "";
        public string Organizer { get; set; } = "";
        public string MeetingStatus { get; set; } = "";
        public string Attendees { get; set; } = "";
        public string EmailAttendees { get; set; } = "";
        public string LocationDetails { get; set; } = "";
        public string CreationTime { get; set; } = "";
        public string LastModificationTime { get; set; } = "";
        public string RecurrenceException { get; set; } = "";
        public string RecurrenceState { get; set; } = "";
        public string Cancelled { get; set; } = "0";
        public string Moved { get; set; } = "0";
        public string Frequency { get; set; } = "";
        public int DurationMinutes { get; set; }
        public int CancelledCount { get; set; }
        public int MovedCount { get; set; }
        public int CancellationsInDateRange { get; set; }
        public int MovesInDateRange { get; set; }
        public int TotalAttendeeCount { get; set; }
        public bool IsOneOnOne { get; set; }
        public bool ShouldIncludeInAnalysis { get; set; } = true;
        public DateTime StartDateTime { get; set; }
        public DateTime EndDateTime { get; set; }
        public DateTime CreationDateTime { get; set; }
        public DateTime LastModificationDateTime { get; set; }
        public MeetingState ActualState { get; set; } = MeetingState.Active;

        // Enhanced properties from MeetingValidationService
        public string ResponseStatus { get; set; } = ""; // e.g. olResponseAccepted
        public string BusyStatus { get; set; } = ""; // e.g. olBusy
        public bool IsRecurringMaster { get; set; } = false;
        public bool IsRecurringException { get; set; } = false;
        public string RecurringSeriesId { get; set; } = "";
        public string StateReason { get; set; } = "";
        public DateTime? OriginalDate { get; set; }
        public DateTime? CancellationDate { get; set; }
        public DateTime? LastMoveDate { get; set; }

        // Validation metadata
        public bool IsValidated { get; set; } = false;
        public DateTime? ValidationTimestamp { get; set; }
        public string ValidationNotes { get; set; } = "";
        public bool IsWithinAnalysisRange { get; set; } = false;
    }

    public enum MeetingState
    {
        Active,
        Cancelled,
        Moved,
        Deleted,
        Phantom
    }

    public class CategoryAnalysis
    {
        public string Category { get; set; } = "";
        public int Count { get; set; }
        public string TotalHours { get; set; } = "";
        public string AvgDuration { get; set; } = "";
    }
}