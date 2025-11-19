using System;
using System.Collections.Generic;
using System.Threading;
using System.Threading.Tasks;
using CalendarAnalyzer.MVVM.Models;

namespace CalendarAnalyzer.MVVM.Services
{
    public interface ICalendarService
    {
        Task<List<CalendarItem>> LoadCalendarDataAsync(string emailFilter, DateTime startDate, DateTime endDate, int maxDuration, string[] ignoreCategories, IProgress<CalendarItem>? progress = null, CancellationToken cancellationToken = default);
        Task ExportToExcelAsync(List<CalendarItem> items, string filePath);
        Task ExportToCsvAsync(List<CalendarItem> items, string filePath);
        Task ExportToJsonAsync(List<CalendarItem> items, string filePath);
    }
}