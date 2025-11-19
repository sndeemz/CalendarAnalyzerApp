using System;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using Caliburn.Micro;
using CalendarAnalyzer.MVVM.Models;
using CalendarAnalyzer.MVVM.Services;
using CalendarAnalyzer.MVVM.Messages;
using Microsoft.Win32;

namespace CalendarAnalyzer.MVVM.ViewModels
{
    public class ShellViewModel : Screen, IHandle<StatusMessageEvent>
    {
        private readonly ICalendarService _calendarService;
        private readonly IEventAggregator _events;
        private CancellationTokenSource _cancellationTokenSource;

        public ShellViewModel(ICalendarService calendarService, IEventAggregator events)
        {
            _calendarService = calendarService;
            _events = events;
            _events.SubscribeOnPublishedThread(this);


            CalendarItems = new ObservableCollection<CalendarItem>();
            CategoryAnalysis = new ObservableCollection<CategoryAnalysis>();

            // Initialize child view models
            AnalyticsViewModel = new AnalyticsViewModel(this);
            CustomDashboardViewModel = new CustomDashboardViewModel(this);

            // Set default date range


            //EndDate = DateTime.Today;
            EndDate = new DateTime(2025, 10, 8);
            //StartDate = DateTime.Today.AddMonths(-1);
            StartDate = new DateTime(2025, 10, 6);
            MaxDuration = 1000;

            EmailAddress = "dmorgun@amazon.lu";
            DisplayName = "Calendar Analyzer";
        }

        // New child view model properties
        public AnalyticsViewModel AnalyticsViewModel { get; }
        public CustomDashboardViewModel CustomDashboardViewModel { get; }

        // Properties
        private string _emailAddress = "";
        public string EmailAddress
        {
            get => _emailAddress;
            set
            {
                _emailAddress = value;
                NotifyOfPropertyChange();
                NotifyOfPropertyChange(() => CanGetData);
            }
        }

        private DateTime _startDate;
        public DateTime StartDate
        {
            get => _startDate;
            set
            {
                _startDate = value;
                NotifyOfPropertyChange();
            }
        }

        private DateTime _endDate;
        public DateTime EndDate
        {
            get => _endDate;
            set
            {
                _endDate = value;
                NotifyOfPropertyChange();
            }
        }

        private int _maxDuration;
        public int MaxDuration
        {
            get => _maxDuration;
            set
            {
                _maxDuration = value;
                NotifyOfPropertyChange();
            }
        }

        private string _ignoreCategories = "";
        public string IgnoreCategories
        {
            get => _ignoreCategories;
            set
            {
                _ignoreCategories = value;
                NotifyOfPropertyChange();
            }
        }

        // Ignore category text values
        private string _ignoreCategory1 = string.Empty;
        public string IgnoreCategory1
        {
            get => _ignoreCategory1;
            set { _ignoreCategory1 = value; NotifyOfPropertyChange(() => IgnoreCategory1); }
        }

        private string _ignoreCategory2 = string.Empty;
        public string IgnoreCategory2
        {
            get => _ignoreCategory2;
            set { _ignoreCategory2 = value; NotifyOfPropertyChange(() => IgnoreCategory2); }
        }

        private string _ignoreCategory3 = string.Empty;
        public string IgnoreCategory3
        {
            get => _ignoreCategory3;
            set { _ignoreCategory3 = value; NotifyOfPropertyChange(() => IgnoreCategory3); }
        }

        private string _ignoreCategory4 = string.Empty;
        public string IgnoreCategory4
        {
            get => _ignoreCategory4;
            set { _ignoreCategory4 = value; NotifyOfPropertyChange(() => IgnoreCategory4); }
        }

        private string _ignoreCategory5 = string.Empty;
        public string IgnoreCategory5
        {
            get => _ignoreCategory5;
            set { _ignoreCategory5 = value; NotifyOfPropertyChange(() => IgnoreCategory5); }
        }

        // Visibility flags for additional ignore-category boxes
        private bool _showIgnore2;
        public bool ShowIgnore2
        {
            get => _showIgnore2;
            set { _showIgnore2 = value; NotifyOfPropertyChange(() => ShowIgnore2); NotifyOfPropertyChange(() => CanRemoveIgnoreCategory); }
        }

        private bool _showIgnore3;
        public bool ShowIgnore3
        {
            get => _showIgnore3;
            set { _showIgnore3 = value; NotifyOfPropertyChange(() => ShowIgnore3); NotifyOfPropertyChange(() => CanRemoveIgnoreCategory); }
        }

        private bool _showIgnore4;
        public bool ShowIgnore4
        {
            get => _showIgnore4;
            set { _showIgnore4 = value; NotifyOfPropertyChange(() => ShowIgnore4); NotifyOfPropertyChange(() => CanRemoveIgnoreCategory); }
        }

        private bool _showIgnore5;
        public bool ShowIgnore5
        {
            get => _showIgnore5;
            set { _showIgnore5 = value; NotifyOfPropertyChange(() => ShowIgnore5); NotifyOfPropertyChange(() => CanRemoveIgnoreCategory); }
        }

        // Method invoked by the + button (Caliburn will call this because of the button name)
        public void AddIgnoreCategory()
        {
            if (!ShowIgnore2)
            {
                ShowIgnore2 = true;
                NotifyOfPropertyChange(() => CanAddIgnoreCategory);
                return;
            }
            if (!ShowIgnore3)
            {
                ShowIgnore3 = true;
                NotifyOfPropertyChange(() => CanAddIgnoreCategory);
                return;
            }
            if (!ShowIgnore4)
            {
                ShowIgnore4 = true;
                NotifyOfPropertyChange(() => CanAddIgnoreCategory);
                return;
            }
            if (!ShowIgnore5)
            {
                ShowIgnore5 = true;
                NotifyOfPropertyChange(() => CanAddIgnoreCategory);
                return;
            }
            // already at max
        }

        public bool CanAddIgnoreCategory => !(ShowIgnore2 && ShowIgnore3 && ShowIgnore4 && ShowIgnore5);

        // Remove last visible ignore category (do not remove the first)
        public void RemoveIgnoreCategory()
        {
            if (ShowIgnore5)
            {
                ShowIgnore5 = false;
                IgnoreCategory5 = string.Empty;
                return;
            }
            if (ShowIgnore4)
            {
                ShowIgnore4 = false;
                IgnoreCategory4 = string.Empty;
                return;
            }
            if (ShowIgnore3)
            {
                ShowIgnore3 = false;
                IgnoreCategory3 = string.Empty;
                return;
            }
            if (ShowIgnore2)
            {
                ShowIgnore2 = false;
                IgnoreCategory2 = string.Empty;
                return;
            }
            // nothing to remove
        }

        public bool CanRemoveIgnoreCategory => ShowIgnore2 || ShowIgnore3 || ShowIgnore4 || ShowIgnore5;

        private bool _isLoading;
        public bool IsLoading
        {
            get => _isLoading;
            set
            {
                _isLoading = value;
                NotifyOfPropertyChange();
                NotifyOfPropertyChange(() => CanGetData);
                NotifyOfPropertyChange(() => CanStopData);
                NotifyOfPropertyChange(() => CanExport);
            }
        }

        private string _statusMessage = "Ready";
        public string StatusMessage
        {
            get => _statusMessage;
            set
            {
                _statusMessage = value;
                NotifyOfPropertyChange();
            }
        }

        private string _recordCount = "";
        public string RecordCount
        {
            get => _recordCount;
            set
            {
                _recordCount = value;
                NotifyOfPropertyChange();
            }
        }

        // Analytics Properties
        private int _totalMeetings;
        public int TotalMeetings
        {
            get => _totalMeetings;
            set
            {
                _totalMeetings = value;
                NotifyOfPropertyChange();
            }
        }

        private double _totalHours;
        public double TotalHours
        {
            get => _totalHours;
            set
            {
                _totalHours = value;
                NotifyOfPropertyChange();
            }
        }

        private int _avgDuration;
        public int AvgDuration
        {
            get => _avgDuration;
            set
            {
                _avgDuration = value;
                NotifyOfPropertyChange();
            }
        }

        private string _busiestDay = "N/A";
        public string BusiestDay
        {
            get => _busiestDay;
            set
            {
                _busiestDay = value;
                NotifyOfPropertyChange();
            }
        }

        // Collections
        public ObservableCollection<CalendarItem> CalendarItems { get; }
        public ObservableCollection<CategoryAnalysis> CategoryAnalysis { get; }

        // Tab visibility properties
        private bool _isDataTabVisible = true;
        public bool IsDataTabVisible
        {
            get => _isDataTabVisible;
            set
            {
                _isDataTabVisible = value;
                NotifyOfPropertyChange();
            }
        }

        private bool _isAnalyticsTabVisible = false;
        public bool IsAnalyticsTabVisible
        {
            get => _isAnalyticsTabVisible;
            set
            {
                _isAnalyticsTabVisible = value;
                NotifyOfPropertyChange();
            }
        }

        private bool _isCustomDashboardTabVisible = false;
        public bool IsCustomDashboardTabVisible
        {
            get => _isCustomDashboardTabVisible;
            set
            {
                _isCustomDashboardTabVisible = value;
                NotifyOfPropertyChange();
            }
        }

        // Commands
        public bool CanGetData => !IsLoading && !string.IsNullOrWhiteSpace(EmailAddress);
        public bool CanStopData => IsLoading;
        public bool CanExport => !IsLoading && CalendarItems.Any();

        public async Task GetData()
        {
            _cancellationTokenSource = new CancellationTokenSource();
            IsLoading = true;
            StatusMessage = "Loading calendar data...";
            CalendarItems.Clear();

            try
            {
                // Build ignore categories from individual textboxes (preferred) and fall back to the legacy comma string
                var fromTextboxes = new[] { IgnoreCategory1, IgnoreCategory2, IgnoreCategory3, IgnoreCategory4, IgnoreCategory5 };
                var fromLegacy = string.IsNullOrWhiteSpace(IgnoreCategories)
                ? Array.Empty<string>()
                : IgnoreCategories.Split(',');

                var ignoreCategories = fromTextboxes
                .Concat(fromLegacy)
                .Where(s => !string.IsNullOrWhiteSpace(s))
                .Select(s => s.Trim())
                .ToArray();

                // Progress callback runs on the UI synchronization context and adds items immediately
                var progress = new Progress<CalendarItem>(ci =>
                {
                    CalendarItems.Add(ci);
                    RecordCount = $"({CalendarItems.Count} records)";
                    StatusMessage = $"Loaded {CalendarItems.Count} meetings...";
                });

                // Await the service; items will be reported via progress as they are discovered
                var returned = await _calendarService.LoadCalendarDataAsync(EmailAddress, StartDate, EndDate, MaxDuration, ignoreCategories, progress, _cancellationTokenSource.Token);

                // Ensure final ordering in the UI collection
                var ordered = CalendarItems.OrderBy(i => i.StartDateTime).ToList();
                CalendarItems.Clear();
                foreach (var it in ordered)
                    CalendarItems.Add(it);

                UpdateAnalytics();
                //StatusMessage = $"Loaded {CalendarItems.Count} meetings";
                RecordCount = $"({CalendarItems.Count} records)";
            }
            catch (OperationCanceledException)
            {
                StatusMessage = "Operation cancelled";
                RecordCount = $"({CalendarItems.Count} records)";
            }
            catch (Exception ex)
            {
                StatusMessage = $"Error: {ex.Message}";
                RecordCount = "";
            }
            finally
            {
                IsLoading = false;
                _cancellationTokenSource?.Dispose();
                _cancellationTokenSource = null;
            }
        }

        public void StopData()
        {
            _cancellationTokenSource?.Cancel();
        }

        public async Task ExportExcel()
        {
            await ExportData("Excel");
        }

        public async Task ExportCsv()
        {
            await ExportData("CSV");
        }

        public async Task ExportJson()
        {
            await ExportData("JSON");
        }

        private async Task ExportData(string format)
        {
            if (!CalendarItems.Any())
            {
                MessageBox.Show("No data to export. Please load calendar data first.", "No Data",
                    MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            var fileExtension = format.ToLower() switch
            {
                "excel" => ".xlsx",
                "csv" => ".csv",
                "json" => ".json",
                _ => ".xlsx"
            };

            var saveFileDialog = new SaveFileDialog
            {
                Filter = format.ToLower() switch
                {
                    "excel" => "Excel files (*.xlsx)|*.xlsx",
                    "csv" => "CSV files (*.csv)|*.csv",
                    "json" => "JSON files (*.json)|*.json",
                    _ => "Excel files (*.xlsx)|*.xlsx"
                },
                DefaultExt = fileExtension,
                FileName = $"CalendarData_{DateTime.Now:yyyyMMdd_HHmmss}{fileExtension}"
            };

            if (saveFileDialog.ShowDialog() == true)
            {
                IsLoading = true;
                StatusMessage = "Exporting data...";

                try
                {
                    var items = CalendarItems.ToList();

                    switch (format.ToLower())
                    {
                        case "excel":
                            await _calendarService.ExportToExcelAsync(items, saveFileDialog.FileName);
                            break;
                        case "csv":
                            await _calendarService.ExportToCsvAsync(items, saveFileDialog.FileName);
                            break;
                        case "json":
                            await _calendarService.ExportToJsonAsync(items, saveFileDialog.FileName);
                            break;
                    }

                    StatusMessage = $"Data exported successfully to {System.IO.Path.GetFileName(saveFileDialog.FileName)}";

                    if (MessageBox.Show("Export completed! Would you like to open the file?", "Export Complete",
                        MessageBoxButton.YesNo, MessageBoxImage.Question) == MessageBoxResult.Yes)
                    {
                        System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo
                        {
                            FileName = saveFileDialog.FileName,
                            UseShellExecute = true
                        });
                    }
                }
                catch (Exception ex)
                {
                    StatusMessage = $"Export failed: {ex.Message}";
                    MessageBox.Show($"Export failed: {ex.Message}", "Export Error",
                        MessageBoxButton.OK, MessageBoxImage.Error);
                }
                finally
                {
                    IsLoading = false;
                }
            }
        }

        // Date preset methods
        public void LastWeek()
        {
            var today = DateTime.Today;
            var daysFromMonday = (int)today.DayOfWeek - 1;
            if (daysFromMonday < 0) daysFromMonday = 6;

            var thisWeekStart = today.AddDays(-daysFromMonday);
            var lastWeekStart = thisWeekStart.AddDays(-7);
            var lastWeekEnd = lastWeekStart.AddDays(6);

            StartDate = lastWeekStart;
            EndDate = lastWeekEnd;
        }

        public void LastMonth()
        {
            var today = DateTime.Today;
            var lastMonth = today.AddMonths(-1);
            var startOfLastMonth = new DateTime(lastMonth.Year, lastMonth.Month, 1);
            var endOfLastMonth = startOfLastMonth.AddMonths(1).AddDays(-1);

            StartDate = startOfLastMonth;
            EndDate = endOfLastMonth;
        }

        public void ThisMonth()
        {
            var today = DateTime.Today;
            var startOfMonth = new DateTime(today.Year, today.Month, 1);
            var endOfMonth = startOfMonth.AddMonths(1).AddDays(-1);

            StartDate = startOfMonth;
            EndDate = endOfMonth;
        }

        public void LastQuarter()
        {
            var today = DateTime.Today;
            var currentQuarter = (today.Month - 1) / 3 + 1;
            var lastQuarter = currentQuarter == 1 ? 4 : currentQuarter - 1;
            var year = currentQuarter == 1 ? today.Year - 1 : today.Year;

            var startOfQuarter = new DateTime(year, (lastQuarter - 1) * 3 + 1, 1);
            var endOfQuarter = startOfQuarter.AddMonths(3).AddDays(-1);

            StartDate = startOfQuarter;
            EndDate = endOfQuarter;
        }

        // Tab switching methods
        public void DataTabButton()
        {
            IsDataTabVisible = true;
            IsAnalyticsTabVisible = false;
            IsCustomDashboardTabVisible = false;
        }

        public void AnalyticsTabButton()
        {
            IsDataTabVisible = false;
            IsAnalyticsTabVisible = true;
            IsCustomDashboardTabVisible = false;

            // update analytics when tab is shown
            UpdateAnalytics();
        }

        public void CustomDashboardTabButton()
        {
            IsDataTabVisible = false;
            IsAnalyticsTabVisible = false;
            IsCustomDashboardTabVisible = true;
        }

        private void UpdateAnalytics()
        {
            if (!CalendarItems.Any())
            {
                TotalMeetings = 0;
                TotalHours = 0;
                AvgDuration = 0;
                BusiestDay = "N/A";
                CategoryAnalysis.Clear();
                return;
            }

            TotalMeetings = CalendarItems.Count;
            var totalMinutes = CalendarItems.Sum(item => item.DurationMinutes);
            TotalHours = Math.Round(totalMinutes / 60.0, 2);

            AvgDuration = totalMinutes / TotalMeetings;

            var dayGroups = CalendarItems.GroupBy(item => item.DayOfWeek)
                .OrderByDescending(g => g.Count())
                .FirstOrDefault();
            BusiestDay = dayGroups?.Key ?? "N/A";

            // Update category analysis
            CategoryAnalysis.Clear();
            var categoryGroups = CalendarItems
                .Where(item => !string.IsNullOrEmpty(item.Category))
                .GroupBy(item => item.Category)
                .Select(g => new CategoryAnalysis
                {
                    Category = g.Key,
                    Count = g.Count(),
                    TotalHours = (g.Sum(item => item.DurationMinutes) / 60.0).ToString("F1"),
                    AvgDuration = $"{g.Average(item => item.DurationMinutes):F0} min"
                })
                .OrderByDescending(c => c.Count)
                .Take(10)
                .ToList();

            foreach (var category in categoryGroups)
            {
                CategoryAnalysis.Add(category);
            }
        }

        public Task HandleAsync(StatusMessageEvent message, CancellationToken cancellationToken)
        {
            StatusMessage = message.Message;
            return Task.CompletedTask;
        }
    }
}