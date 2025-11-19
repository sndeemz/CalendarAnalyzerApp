using CalendarAnalyzer.MVVM.Messages;
using CalendarAnalyzer.MVVM.Models;
using CalendarAnalyzer.MVVM.ViewModels;
using Caliburn.Micro;
using Microsoft.Office.Interop.Excel;
using Microsoft.Office.Interop.Outlook;
using Newtonsoft.Json;
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Threading;

namespace CalendarAnalyzer.MVVM.Services
{
    public class CalendarService : ICalendarService
    {
        private readonly IEventAggregator _events;

        public CalendarService(IEventAggregator events)
        {
            _events = events;
        }

        public async Task<List<CalendarItem>> LoadCalendarDataAsync(string emailFilter, DateTime startDate, DateTime endDate, int maxDuration, string[] ignoreCategories, IProgress<CalendarItem>? progress = null, CancellationToken cancellationToken = default)
        {
            return await Task.Run(() => LoadCalendarData(emailFilter, startDate, endDate, maxDuration, ignoreCategories, progress, cancellationToken), cancellationToken);
        }

        private List<CalendarItem> LoadCalendarData(string emailFilter, DateTime startDate, DateTime endDate, int maxDuration, string[] ignoreCategories, IProgress<CalendarItem>? progress = null, CancellationToken cancellationToken = default)
        {
            var items = new List<CalendarItem>();
            Microsoft.Office.Interop.Outlook.Application? outlookApp = null;
            NameSpace? nameSpace = null;
            MAPIFolder? calendarFolder = null;
            var recurringAppointments = new List<AppointmentItem>();
            try
            {
                // Try multiple approaches to create Outlook application
                try
                {
                    // First try: Direct instantiation
                    outlookApp = new Microsoft.Office.Interop.Outlook.Application();
                }
                catch (System.Runtime.InteropServices.COMException)
                {
                    // Second try: Create via COM
                    var outlookType = Type.GetTypeFromProgID("Outlook.Application");
                    if (outlookType != null)
                    {
                        outlookApp = (Microsoft.Office.Interop.Outlook.Application?)Activator.CreateInstance(outlookType);
                    }

                    if (outlookApp == null)
                    {
                        throw new System.Exception("Could not create Outlook application. Please ensure Microsoft Outlook is installed and try running it first.");
                    }
                }
                catch (System.IO.FileNotFoundException)
                {
                    throw new System.Exception("Office Interop assemblies not found. Please install Microsoft Office.");
                }
                catch (System.Exception ex) when (ex.Message.Contains("office, Version=15.0.0.0"))
                {
                    throw new System.Exception("Office version conflict detected. Please try:\n1. Restart the application\n2. Ensure Outlook is running\n3. Install Office updates");
                }

                nameSpace = outlookApp!.GetNamespace("MAPI");

                try
                {
                    var recipient = nameSpace.CreateRecipient(emailFilter);
                    recipient.Resolve();

                    if (recipient.Resolved)
                    {
                        calendarFolder = nameSpace.GetSharedDefaultFolder(recipient, OlDefaultFolders.olFolderCalendar);
                        calendarFolder.Items.IncludeRecurrences = true;
                        calendarFolder.Items.Sort("[Start]");
                    }
                    else
                    {

                        throw new System.Exception($"Could not resolve email address: {emailFilter}");
                    }
                }
                catch
                {
                    calendarFolder = nameSpace.GetDefaultFolder(OlDefaultFolders.olFolderCalendar);
                }

                Items appointments = null;
                var totalCount = 0;
                var processedCount = 0;
                int appt_count = 0;
                var finalFilteredList = new List<AppointmentItem>();
                try
                {
                    _events.PublishOnUIThreadAsync(new StatusMessageEvent($"Finding appointments between {startDate} and {endDate}"));
                    
                    var filter = $"[Start] >= '{startDate:MM/dd/yyyy} 00:00' AND [Start] <= '{endDate:MM/dd/yyyy} 23:59' ";

                    // Configure items
                    var allItems = calendarFolder.Items;
                    allItems.IncludeRecurrences = true;
                    allItems.Sort("[Start]");

                    appointments = calendarFolder.Items.Restrict(filter);
                    totalCount = appointments.Count;
                    //appointments.Sort("[Start]");
                    //appointments.IncludeRecurrences = true;
                    
                    _events.PublishOnUIThreadAsync(new StatusMessageEvent($"Found total {totalCount} appointments..."));
                    Thread.Sleep(1800);
                    _events.PublishOnUIThreadAsync(new StatusMessageEvent($"Removing Cancelled Appointments and out of date range appointments and ignoring categories if any"));
                    //appointments.IncludeRecurrences = true;

                    appointments.IncludeRecurrences = true;
                    appointments.Sort("[Start]");
                    foreach (var item in appointments)
                    {
                        cancellationToken.ThrowIfCancellationRequested();
                        
                        if (item is AppointmentItem appt)
                        {

                            if (appt.Duration > maxDuration)
                                continue;

                            // Date check after recurrence expansion
                            var appointmentDate = appt.Start.Date;
                            if (appointmentDate < startDate.Date || appointmentDate > endDate.Date)
                                continue;
 

                            // Skip if subject contains "cancelled"
                            var subjectCancelled =
                                appt.Subject != null &&
                                appt.Subject.Contains("cancelled", StringComparison.OrdinalIgnoreCase);

                            if (subjectCancelled)
                            {
                                continue;
                            }

                            // Skip if any ignored category matches
                            var hasIgnoredCategory =
                                ignoreCategories.Any() &&
                                !string.IsNullOrEmpty(appt.Categories) &&
                                ignoreCategories.Any(cat => appt.Categories.Contains(cat));

                            if (hasIgnoredCategory)
                            {
                                continue;
                            }

                            // All checks passed
                            finalFilteredList.Add(appt);

                        }
                    }
                    appt_count = finalFilteredList.Count;
                    _events.PublishOnUIThreadAsync(new StatusMessageEvent($"Total Valid appointments are {appt_count} ..."));


                }
                catch (System.Exception ex)
                {
                    _events.PublishOnUIThreadAsync(new StatusMessageEvent($"MM/dd/yyyy filter failed: {ex.Message}"));
                }

                _events.PublishOnUIThreadAsync(new StatusMessageEvent($"Processing {appt_count} appointments..."));

                // Cache per-series exception counts so we compute moved/cancelled once per series
                var seriesCounts = new Dictionary<string, (int moved, int cancelled)>();

                foreach (AppointmentItem appointment in finalFilteredList)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    
                    try
                    {
                       
                        // For recurring items, attempt to determine a stable series id and compute counts once
                        string? seriesId = null;
                        if (appointment.IsRecurring)
                        {
                            try
                            {
                               
                                    recurringAppointments.Add(appointment);
                                    //_events.PublishOnUIThreadAsync(new StatusMessageEvent($"Found recurring series: {appointment.Subject}"));
                                    continue; // We'll process this separately
                            }
                            catch (System.Exception ex)
                            {
                                _events.PublishOnUIThreadAsync(new StatusMessageEvent($"Failed to determine series id: {ex.Message}"));
                            }
                        }



                        var item = CreateCalendarItem(appointment, startDate, endDate, false);
                        if (item != null)
                        {
                            // If we have series-level counts, apply them to the generated item (avoid double counting)
                            if (seriesId != null && seriesCounts.TryGetValue(seriesId, out var counts))
                            {
                                item.MovedCount = counts.moved;
                                item.Moved = counts.moved > 0 ? "1" : "0";
                                item.MovesInDateRange = counts.moved;

                                item.CancelledCount = counts.cancelled;
                                item.Cancelled = counts.cancelled > 0 ? "1" : "0";
                                item.CancellationsInDateRange = counts.cancelled;
                            }

                            items.Add(item);
                            processedCount++;
                            // report item to caller UI
                            progress?.Report(item);
                            _events.PublishOnUIThreadAsync(new StatusMessageEvent($"Loaded {processedCount} appointments of  {appt_count} appointments..."));
                        }
                    }
                    catch
                    {
                        // Skip problematic appointments
                    }
                }
                foreach (var recurringAppt in recurringAppointments)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    
                    try
                    {
                        _events.PublishOnUIThreadAsync(new StatusMessageEvent($"Loaded {processedCount} appointments of  {appt_count} appointments...\" \n\nFound Reccuring series {recurringAppt.Subject}..."));
                        var item = CreateCalendarItem(recurringAppt, startDate, endDate, true);
                        if (item != null)
                        {
                            items.Add(item);
                            processedCount++;
                            progress?.Report(item);
                            _events.PublishOnUIThreadAsync(new StatusMessageEvent($"Loaded {processedCount} appointments of  {appt_count} appointments..."));
                        }

                    }
                    catch (System.Exception ex)
                    {
                        Debug.WriteLine($"Error processing recurring appointment: {ex.Message}");
                    }
                }
            }
            finally
            {
                if (calendarFolder != null) Marshal.ReleaseComObject(calendarFolder);
                if (nameSpace != null) Marshal.ReleaseComObject(nameSpace);
                if (outlookApp != null) Marshal.ReleaseComObject(outlookApp);
                
            }

            return items;
        }

        private CalendarItem? CreateCalendarItem(AppointmentItem appointment, DateTime startDate, DateTime endDate, bool isReccuring)
        {
            try
            {
                var currentStartTime = appointment.Start;
                var currentEndTime = appointment.End;

                var frequency = "Non-Recurring";
                var movedCount = 0;
                var cancelledCount = 0;

                // -------------------------
                // COUNT MOVED / CANCELLED
                // -------------------------
                if (isReccuring == true)
                {
                    RecurrencePattern rp = appointment.GetRecurrencePattern();
                    frequency = GetRecurrenceTypeName(rp.RecurrenceType, rp.Interval);

                    foreach (Microsoft.Office.Interop.Outlook.Exception ex in rp.Exceptions)
                    {
                        DateTime original = ex.OriginalDate;

                        if (original >= startDate && original <= endDate)
                        {
                            if (ex.Deleted)
                                cancelledCount++;
                            else if (ex.AppointmentItem != null &&
                                     ex.AppointmentItem.Start != original)
                                movedCount++;
                        }
                    }

                    Marshal.ReleaseComObject(rp);
                }
                else
                {
                    if (appointment.MeetingStatus == OlMeetingStatus.olMeetingCanceled ||
                        appointment.MeetingStatus == OlMeetingStatus.olMeetingReceivedAndCanceled)
                    {
                        cancelledCount = 1;
                    }
                }

                // -------------------------
                // BUILD ITEM
                // -------------------------
                var item = new CalendarItem
                {
                    OutlookId = appointment.EntryID ?? "",
                    Category = appointment.Categories ?? "",
                    Title = appointment.Subject ?? "",
                    Date = currentStartTime.ToString("yyyy-MM-dd"),
                    StartTime = currentStartTime.ToString("HH:mm"),
                    EndTime = currentEndTime.ToString("HH:mm"),
                    Duration = appointment.Duration.ToString(),
                    DayOfWeek = GetWeekdayName(currentStartTime.DayOfWeek),
                    Organizer = appointment.Organizer ?? "",
                    MeetingStatus = GetMeetingStatusText(appointment.ResponseStatus),
                    LocationDetails = appointment.Location ?? "",
                    CreationTime = appointment.CreationTime.ToString("yyyy-MM-dd HH:mm:ss"),
                    LastModificationTime = appointment.LastModificationTime.ToString("yyyy-MM-dd HH:mm:ss"),

                    RecurrenceState = frequency,

                    // Core counts & flags
                    Cancelled = cancelledCount > 0 ? "1" : "0",
                    CancelledCount = cancelledCount,
                    CancellationsInDateRange = cancelledCount,

                    MovedCount = movedCount,
                    MovesInDateRange = movedCount,
                    Moved = movedCount > 0 ? "1" : "0",

                    StartDateTime = currentStartTime,
                    EndDateTime = currentEndTime,
                    CreationDateTime = appointment.CreationTime,
                    LastModificationDateTime = appointment.LastModificationTime,
                    DurationMinutes = appointment.Duration,
                    Frequency = frequency
                };

                // -------------------------
                // RESPONSE / BUSY STATUS
                // -------------------------
                try { item.ResponseStatus = appointment.ResponseStatus.ToString(); }
                catch { item.ResponseStatus = "Unknown"; }

                try { item.BusyStatus = appointment.BusyStatus.ToString(); }
                catch { item.BusyStatus = "Unknown"; }

                // -------------------------
                // ATTENDEES
                // -------------------------
                try
                {
                    var attendeeNames = new List<string>();
                    var attendeeEmails = new List<string>();

                    if (appointment.Recipients != null)
                    {
                        foreach (Recipient r in appointment.Recipients)
                        {
                            try
                            {
                                var name = r.Name ?? "";
                                var address = r.Address ?? "";

                                if (!string.IsNullOrEmpty(name) && !IsConferenceSystem(name))
                                    attendeeNames.Add(name);

                                if (!string.IsNullOrEmpty(address) && !IsConferenceSystem(address))
                                    attendeeEmails.Add(address);
                            }
                            finally
                            {
                                try { Marshal.ReleaseComObject(r); } catch { }
                            }
                        }
                    }

                    item.EmailAttendees = string.Join("; ", attendeeEmails);
                    item.Attendees = string.Join("; ", attendeeNames);

                    item.TotalAttendeeCount = Math.Max(attendeeNames.Count, attendeeEmails.Count);
                    if (item.TotalAttendeeCount == 1) item.TotalAttendeeCount = 2;  // include organizer
                    else if (item.TotalAttendeeCount == 0) item.TotalAttendeeCount = 1;

                    item.IsOneOnOne = item.TotalAttendeeCount == 2;
                }
                catch { }

                // -------------------------
                // FLAGS
                // -------------------------
                item.IsValidated = true;
                item.ValidationTimestamp = DateTime.Now;
                item.IsWithinAnalysisRange = item.StartDateTime >= startDate &&
                                             item.StartDateTime <= endDate;

                if (string.IsNullOrEmpty(item.MeetingStatus))
                    item.MeetingStatus = GetMeetingStatusText(appointment.ResponseStatus);

                return item;
            }
            catch
            {
                return null;
            }
        }


        private static string GetMeetingStatusText(OlResponseStatus status)
        {
            return status switch
            {
                OlResponseStatus.olResponseAccepted => "ACCEPTED",
                OlResponseStatus.olResponseDeclined => "DECLINED",
                OlResponseStatus.olResponseNone => "NO RESPONSE NEEDED",
                OlResponseStatus.olResponseNotResponded => "NOT RESPONDED",
                OlResponseStatus.olResponseOrganized => "OWNERS MEETING",
                OlResponseStatus.olResponseTentative => "TENTATIVE",
                _ => "UNKNOWN"
            };
        }

        private static string GetRecurrenceTypeName(OlRecurrenceType recurrenceType, int interval)
        {
            return recurrenceType switch
            {
                OlRecurrenceType.olRecursDaily => "Daily",
                OlRecurrenceType.olRecursWeekly => interval switch
                {
                    1 => "Weekly",
                    2 => "Bi-Weekly",
                    _ => $"Weekly (Interval {interval})"
                },
                OlRecurrenceType.olRecursMonthly => interval switch
                {
                    1 => "Monthly-ExactDay",
                    2 => "Bi-Monthly-ExactDay",
                    3 => "Quarterly-ExactDay",
                    _ => $"Monthly (Interval {interval})"
                },
                OlRecurrenceType.olRecursMonthNth => interval switch
                {
                    1 => "Monthly",
                    2 => "Bi-Monthly",
                    3 => "Quarterly",
                    _ => $"MonthlyNth (Interval {interval})"
                },
                OlRecurrenceType.olRecursYearly => "Yearly",
                OlRecurrenceType.olRecursYearNth => "YearlyNth",
                _ => "Unknown"
            };
        }

        private static string GetWeekdayName(DayOfWeek dayOfWeek)
        {
            return dayOfWeek switch
            {
                DayOfWeek.Sunday => "Sunday",
                DayOfWeek.Monday => "Monday",
                DayOfWeek.Tuesday => "Tuesday",
                DayOfWeek.Wednesday => "Wednesday",
                DayOfWeek.Thursday => "Thursday",
                DayOfWeek.Friday => "Friday",
                DayOfWeek.Saturday => "Saturday",
                _ => dayOfWeek.ToString()
            };
        }

        private static bool IsConferenceSystem(string nameOrEmail)
        {
            if (string.IsNullOrEmpty(nameOrEmail)) return false;

            var lowerName = nameOrEmail.ToLower();
            var conferenceKeywords = new[]
            {
                "chime", "zoom", "teams", "webex", "skype", "meet", "conference",
                "room", "bot", "noreply", "no-reply", "donotreply", "system",
                "automated", "calendar", "booking", "scheduler"
            };

            return conferenceKeywords.Any(keyword => lowerName.Contains(keyword));
        }

        public async Task ExportToExcelAsync(List<CalendarItem> items, string filePath)
        {
            await Task.Run(() =>
            {
                Microsoft.Office.Interop.Excel.Application? excelApp = null;
                Workbook? workbook = null;
                Worksheet? worksheet = null;

                try
                {
                    excelApp = new Microsoft.Office.Interop.Excel.Application();
                    workbook = excelApp.Workbooks.Add();
                    worksheet = (Worksheet)workbook.ActiveSheet;

                    var headers = new[] { "Date", "Start", "End", "Title", "Duration", "Category",
                        "Organizer", "Location", "Attendees", "Status", "1:1", "Cancelled", "Moved",
                        "Created", "Modified", "Recurring" };

                    for (int i = 0; i < headers.Length; i++)
                    {
                        worksheet.Cells[1, i + 1] = headers[i];
                    }

                    for (int i = 0; i < items.Count; i++)
                    {
                        var item = items[i];
                        var row = i + 2;

                        worksheet.Cells[row, 1] = item.Date;
                        worksheet.Cells[row, 2] = item.StartTime;
                        worksheet.Cells[row, 3] = item.EndTime;
                        worksheet.Cells[row, 4] = item.Title;
                        worksheet.Cells[row, 5] = item.Duration;
                        worksheet.Cells[row, 6] = item.Category;
                        worksheet.Cells[row, 7] = item.Organizer;
                        worksheet.Cells[row, 8] = item.LocationDetails;
                        worksheet.Cells[row, 9] = item.Attendees;
                        worksheet.Cells[row, 10] = item.MeetingStatus;
                        worksheet.Cells[row, 11] = item.IsOneOnOne ? "Yes" : "No";
                        worksheet.Cells[row, 12] = item.CancelledCount;
                        worksheet.Cells[row, 13] = item.MovedCount;
                        worksheet.Cells[row, 14] = item.CreationTime;
                        worksheet.Cells[row, 15] = item.LastModificationTime;
                        worksheet.Cells[row, 16] = item.RecurrenceState;
                    }

                    worksheet.Columns.AutoFit();
                    workbook.SaveAs(filePath);
                }
                finally
                {
                    if (worksheet != null) Marshal.ReleaseComObject(worksheet);
                    if (workbook != null) { workbook.Close(); Marshal.ReleaseComObject(workbook); }
                    if (excelApp != null) { excelApp.Quit(); Marshal.ReleaseComObject(excelApp); }
                }
            });
        }

        public async Task ExportToCsvAsync(List<CalendarItem> items, string filePath)
        {
            await Task.Run(() =>
            {
                var csv = new StringBuilder();
                csv.AppendLine("Date,Start,End,Title,Duration,Category,Organizer,Location,Attendees,Status,1:1,Cancelled,Moved,Created,Modified,Recurring");

                foreach (var item in items)
                {
                    var line = string.Format("\"{0}\",\"{1}\",\"{2}\",\"{3}\",\"{4}\",\"{5}\",\"{6}\",\"{7}\",\"{8}\",\"{9}\",\"{10}\",\"{11}\",\"{12}\",\"{13}\",\"{14}\",\"{15}\"",
                        item.Date, item.StartTime, item.EndTime, item.Title, item.Duration, item.Category,
                        item.Organizer, item.LocationDetails, item.Attendees, item.MeetingStatus,
                        item.IsOneOnOne ? "Yes" : "No", item.CancelledCount, item.MovedCount,
                        item.CreationTime, item.LastModificationTime, item.RecurrenceState);
                    csv.AppendLine(line);
                }

                File.WriteAllText(filePath, csv.ToString());
            });
        }

        public async Task ExportToJsonAsync(List<CalendarItem> items, string filePath)
        {
            await Task.Run(() =>
            {
                var json = JsonConvert.SerializeObject(items, Formatting.Indented);
                File.WriteAllText(filePath, json);
            });
        }
    }
}