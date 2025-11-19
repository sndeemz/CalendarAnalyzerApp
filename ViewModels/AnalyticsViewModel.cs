using Caliburn.Micro;
using System.Collections.ObjectModel;
using System.ComponentModel;
using CalendarAnalyzer.MVVM.Models;
using System.Linq;
using System.Collections.Specialized;
using System.Collections.Generic;
using System.Windows.Controls;
using System.Windows.Shapes;
using System.Windows.Media;
using System.Windows;

namespace CalendarAnalyzer.MVVM.ViewModels
{
    public class AnalyticsViewModel : Screen
    {
        private readonly ShellViewModel _parent;

        public AnalyticsViewModel(ShellViewModel parent)
        {
            _parent = parent;
            // Keep reference to the parent's CategoryAnalysis collection
            CategoryAnalysis = _parent.CategoryAnalysis;

            // Relay property changes from parent
            if (_parent is INotifyPropertyChanged inpc)
            {
                inpc.PropertyChanged += (s, e) =>
                {
                    // Notify UI when parent properties change
                    NotifyOfPropertyChange(e.PropertyName);

                    // When CalendarItems or analytics values update, refresh computed lists
                    if (e.PropertyName == nameof(ShellViewModel.CalendarItems) || e.PropertyName == nameof(ShellViewModel.TotalMeetings))
                    {
                        NotifyAllComputedProperties();
                    }
                };
            }

            // Watch collection changes to update computed properties
            if (_parent.CalendarItems is INotifyCollectionChanged incc)
            {
                incc.CollectionChanged += (s, e) => NotifyAllComputedProperties();
            }
        }
        
        protected override void OnViewLoaded(object view)
        {
            base.OnViewLoaded(view);
            // Delay chart rendering to ensure canvas dimensions are available
            System.Windows.Threading.Dispatcher.CurrentDispatcher.BeginInvoke(
                new System.Action(() => RefreshCharts()),
                System.Windows.Threading.DispatcherPriority.Loaded);
        }

        private void NotifyAllComputedProperties()
        {
            NotifyOfPropertyChange(() => TotalMeetings);
            NotifyOfPropertyChange(() => TotalHours);
            NotifyOfPropertyChange(() => AvgDuration);
            NotifyOfPropertyChange(() => BusiestDay);

            NotifyOfPropertyChange(() => TopOrganizersByCount);
            NotifyOfPropertyChange(() => TopOrganizersByHours);
            NotifyOfPropertyChange(() => FrequentTitles);
            NotifyOfPropertyChange(() => LongestTitles);
            NotifyOfPropertyChange(() => CancelledByOrganizer);
            NotifyOfPropertyChange(() => CancelledByTitle);
            NotifyOfPropertyChange(() => MovedByOrganizer);
            NotifyOfPropertyChange(() => MovedByTitle);
            NotifyOfPropertyChange(() => SeriesAnalysis);
            NotifyOfPropertyChange(() => OneOnOneMeetings);

            // new lists
            NotifyOfPropertyChange(() => MeetingsByDay);
            NotifyOfPropertyChange(() => DurationDistribution);
            NotifyOfPropertyChange(() => MaxMeetingCount);
            NotifyOfPropertyChange(() => MaxDurationBucketCount);
            
            // Refresh charts
            RefreshCharts();
        }

        public int TotalMeetings => _parent.TotalMeetings;
        public double TotalHours => _parent.TotalHours;
        public int AvgDuration => _parent.AvgDuration;
        public string BusiestDay => _parent.BusiestDay;
        public ObservableCollection<CategoryAnalysis> CategoryAnalysis { get; }
        
        // Meetings by day
        public IEnumerable<DayCount> MeetingsByDay
        {
            get
            {
                var groups = _parent.CalendarItems
                 .GroupBy(i => i.DayOfWeek)
                 .Select(g => new DayCount { Day = g.Key, Count = g.Count() })
                 .OrderByDescending(d => d.Count)
                 .ToList();

                // ensure all days appear (optional)
                var ordered = new[] { "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday" };
                var result = ordered.Select(day => groups.FirstOrDefault(g => g.Day == day) ?? new DayCount { Day = day, Count =0 }).ToList();
                return result;
            }
        }

        public int MaxMeetingCount => MeetingsByDay.Any() ? MeetingsByDay.Max(d => d.Count) :1;

        // Duration distribution buckets
        public IEnumerable<BucketCount> DurationDistribution
        {
            get
            {
                var buckets = new List<BucketCount>
                {
                    new BucketCount { Label = "<30 min", Count =0 },
                    new BucketCount { Label = "30-60 min", Count =0 },
                    new BucketCount { Label = "60-120 min", Count =0 },
                    new BucketCount { Label = ">120 min", Count =0 }
                };

                foreach (var it in _parent.CalendarItems)
                {
                    var m = it.DurationMinutes;
                    if (m <30) buckets[0].Count++;
                    else if (m <60) buckets[1].Count++;
                    else if (m <120) buckets[2].Count++;
                    else buckets[3].Count++;
                }

                return buckets;
            }
        }

        public int MaxDurationBucketCount => DurationDistribution.Any() ? DurationDistribution.Max(b => b.Count) :1;

        // Computed summaries (existing)
        public IEnumerable<CategoryAnalysis> TopOrganizersByCount
        {
            get
            {
                return _parent.CalendarItems
                 .Where(i => !string.IsNullOrEmpty(i.Organizer))
                 .GroupBy(i => i.Organizer)
                 .Select(g => new CategoryAnalysis
                 {
                     Category = g.Key,
                     Count = g.Count(),
                     TotalHours = (g.Sum(x => x.DurationMinutes) /60.0).ToString("F1"),
                     AvgDuration = $"{g.Average(x => x.DurationMinutes):F0} min"
                 })
                 .OrderByDescending(x => x.Count)
                 .Take(5)
                 .ToList();
            }
        }

        public IEnumerable<CategoryAnalysis> TopOrganizersByHours
        {
            get
            {
                return _parent.CalendarItems
                 .Where(i => !string.IsNullOrEmpty(i.Organizer))
                 .GroupBy(i => i.Organizer)
                 .Select(g => new CategoryAnalysis
                 {
                     Category = g.Key,
                     Count = g.Count(),
                     TotalHours = (g.Sum(x => x.DurationMinutes) /60.0).ToString("F1"),
                     AvgDuration = $"{g.Average(x => x.DurationMinutes):F0} min"
                 })
                 .OrderByDescending(x => double.Parse(x.TotalHours))
                 .Take(5)
                 .ToList();
            }
        }

        public IEnumerable<CategoryAnalysis> FrequentTitles
        {
            get
            {
                return _parent.CalendarItems
                 .Where(i => !string.IsNullOrEmpty(i.Title))
                 .GroupBy(i => i.Title)
                 .Select(g => new CategoryAnalysis
                 {
                     Category = g.Key,
                     Count = g.Count(),
                     TotalHours = (g.Sum(x => x.DurationMinutes) /60.0).ToString("F1"),
                     AvgDuration = $"{g.Average(x => x.DurationMinutes):F0} min"
                 })
                 .OrderByDescending(x => x.Count)
                 .Take(10)
                 .ToList();
            }
        }

        public IEnumerable<CategoryAnalysis> LongestTitles
        {
            get
            {
                return _parent.CalendarItems
                 .Where(i => !string.IsNullOrEmpty(i.Title))
                 .GroupBy(i => i.Title)
                 .Select(g => new CategoryAnalysis
                 {
                     Category = g.Key,
                     Count = g.Count(),
                     TotalHours = (g.Sum(x => x.DurationMinutes) /60.0).ToString("F1"),
                     AvgDuration = $"{g.Average(x => x.DurationMinutes):F0} min"
                 })
                 .OrderByDescending(x => double.Parse(x.TotalHours))
                 .Take(10)
                 .ToList();
            }
        }

        public IEnumerable<CategoryAnalysis> CancelledByOrganizer
        {
            get
            {
                return _parent.CalendarItems
                 .Where(i => i.Cancelled == "1")
                 .GroupBy(i => i.Organizer)
                 .Select(g => new CategoryAnalysis
                 {
                     Category = g.Key,
                     Count = g.Count(),
                     TotalHours = (g.Sum(x => x.DurationMinutes) /60.0).ToString("F1"),
                     AvgDuration = $"{g.Average(x => x.DurationMinutes):F0} min"
                 })
                 .OrderByDescending(x => x.Count)
                 .Take(5)
                 .ToList();
            }
        }

        public IEnumerable<CategoryAnalysis> CancelledByTitle
        {
            get
            {
                return _parent.CalendarItems
                 .Where(i => i.Cancelled == "1")
                 .GroupBy(i => i.Title)
                 .Select(g => new CategoryAnalysis
                 {
                     Category = g.Key,
                     Count = g.Count(),
                     TotalHours = (g.Sum(x => x.DurationMinutes) /60.0).ToString("F1"),
                     AvgDuration = $"{g.Average(x => x.DurationMinutes):F0} min"
                 })
                 .OrderByDescending(x => x.Count)
                 .Take(10)
                 .ToList();
            }
        }

        public IEnumerable<CategoryAnalysis> MovedByOrganizer
        {
            get
            {
                return _parent.CalendarItems
                 .Where(i => i.Moved == "1")
                 .GroupBy(i => i.Organizer)
                 .Select(g => new CategoryAnalysis
                 {
                     Category = g.Key,
                     Count = g.Count(),
                     TotalHours = (g.Sum(x => x.DurationMinutes) /60.0).ToString("F1"),
                     AvgDuration = $"{g.Average(x => x.DurationMinutes):F0} min"
                 })
                 .OrderByDescending(x => x.Count)
                 .Take(5)
                 .ToList();
            }
        }

        public IEnumerable<CategoryAnalysis> MovedByTitle
        {
            get
            {
                return _parent.CalendarItems
                 .Where(i => i.Moved == "1")
                 .GroupBy(i => i.Title)
                 .Select(g => new CategoryAnalysis
                 {
                     Category = g.Key,
                     Count = g.Count(),
                     TotalHours = (g.Sum(x => x.DurationMinutes) /60.0).ToString("F1"),
                     AvgDuration = $"{g.Average(x => x.DurationMinutes):F0} min"
                 })
                 .OrderByDescending(x => x.Count)
                 .Take(10)
                 .ToList();
            }
        }

        public IEnumerable<SeriesAnalysisItem> SeriesAnalysis
        {
            get
            {
                return _parent.CalendarItems
                 .Where(i => !string.IsNullOrEmpty(i.RecurringSeriesId))
                 .GroupBy(i => i.RecurringSeriesId)
                 .Select(g => new SeriesAnalysisItem
                 {
                     SeriesId = g.Key,
                     Category = g.First().Category,
                     Frequency = g.First().Frequency,
                     Title = g.First().Title,
                     Duration = g.Average(x => x.DurationMinutes),
                     MovedCount = g.Sum(x => x.MovedCount),
                     CancelledCount = g.Sum(x => x.CancelledCount),
                     TotalOccurrences = g.Count(),
                     TotalHours = (g.Sum(x => x.DurationMinutes) /60.0)
                 })
                 .OrderByDescending(x => x.TotalOccurrences)
                 .ToList();
            }
        }

        public IEnumerable<CalendarItem> OneOnOneMeetings
        {
            get
            {
                return _parent.CalendarItems
                 .Where(i => i.IsOneOnOne)
                 .OrderByDescending(i => i.StartDateTime)
                 .ToList();
            }
        }

        // Local DTO for series analysis
        public class SeriesAnalysisItem
        {
            public string SeriesId { get; set; } = "";
            public string Category { get; set; } = "";
            public string Frequency { get; set; } = "";
            public string Title { get; set; } = "";
            public double Duration { get; set; }
            public int MovedCount { get; set; }
            public int CancelledCount { get; set; }
            public int TotalOccurrences { get; set; }
            public double TotalHours { get; set; }
        }

        // Chart rendering methods
        private void RefreshCharts()
        {
            var view = GetView() as UserControl;
            if (view == null) return;
            
            var meetingsByDayCanvas = view.FindName("MeetingsByDay") as Canvas;
            var durationDistributionCanvas = view.FindName("DurationDistribution") as Canvas;
            var timeAnalysisCanvas = view.FindName("TimeAnalysisChart") as Canvas;
            var meetingsPerCategoryCanvas = view.FindName("MeetingsPerCategoryChart") as Canvas;
            var hoursPerCategoryCanvas = view.FindName("HoursPerCategoryChart") as Canvas;
            
            if (meetingsByDayCanvas != null) RenderMeetingsByDayChart(meetingsByDayCanvas);
            if (durationDistributionCanvas != null) RenderDurationDistributionChart(durationDistributionCanvas);
            if (timeAnalysisCanvas != null) RenderTimeAnalysisChart(timeAnalysisCanvas);
            if (meetingsPerCategoryCanvas != null) RenderMeetingsPerCategoryChart(meetingsPerCategoryCanvas);
            if (hoursPerCategoryCanvas != null) RenderHoursPerCategoryChart(hoursPerCategoryCanvas);
        }
        
        private void RenderMeetingsByDayChart(Canvas canvas)
        {
            canvas.Children.Clear();
            var data = MeetingsByDay.ToList();
            if (!data.Any()) return;
            
            var maxCount = MaxMeetingCount;
            var barWidth = (canvas.ActualWidth > 0 ? canvas.ActualWidth : 400) / data.Count - 10;
            var chartHeight = canvas.ActualHeight > 0 ? canvas.ActualHeight : 280;
            
            for (int i = 0; i < data.Count; i++)
            {
                var item = data[i];
                var barHeight = (item.Count / (double)maxCount) * (chartHeight - 40);
                
                var bar = new Rectangle
                {
                    Width = barWidth,
                    Height = barHeight,
                    Fill = new SolidColorBrush(Color.FromRgb(0, 122, 255)),
                    Stroke = new SolidColorBrush(Colors.White),
                    StrokeThickness = 1
                };
                
                Canvas.SetLeft(bar, i * (barWidth + 10) + 5);
                Canvas.SetTop(bar, chartHeight - barHeight - 20);
                canvas.Children.Add(bar);
                
                var label = new TextBlock
                {
                    Text = item.Day.Substring(0, 3),
                    Foreground = new SolidColorBrush(Colors.White),
                    FontSize = 10,
                    HorizontalAlignment = HorizontalAlignment.Center
                };
                
                Canvas.SetLeft(label, i * (barWidth + 10) + 5);
                Canvas.SetTop(label, chartHeight - 15);
                canvas.Children.Add(label);
                
                var countLabel = new TextBlock
                {
                    Text = item.Count.ToString(),
                    Foreground = new SolidColorBrush(Colors.White),
                    FontSize = 10,
                    HorizontalAlignment = HorizontalAlignment.Center
                };
                
                Canvas.SetLeft(countLabel, i * (barWidth + 10) + 5);
                Canvas.SetTop(countLabel, chartHeight - barHeight - 35);
                canvas.Children.Add(countLabel);
            }
        }
        
        private void RenderDurationDistributionChart(Canvas canvas)
        {
            canvas.Children.Clear();
            var data = DurationDistribution.ToList();
            if (!data.Any()) return;
            
            var maxCount = MaxDurationBucketCount;
            var barWidth = (canvas.ActualWidth > 0 ? canvas.ActualWidth : 400) / data.Count - 10;
            var chartHeight = canvas.ActualHeight > 0 ? canvas.ActualHeight : 280;
            
            for (int i = 0; i < data.Count; i++)
            {
                var item = data[i];
                var barHeight = maxCount > 0 ? (item.Count / (double)maxCount) * (chartHeight - 40) : 0;
                
                var bar = new Rectangle
                {
                    Width = barWidth,
                    Height = barHeight,
                    Fill = new SolidColorBrush(Color.FromRgb(255, 149, 0)),
                    Stroke = new SolidColorBrush(Colors.White),
                    StrokeThickness = 1
                };
                
                Canvas.SetLeft(bar, i * (barWidth + 10) + 5);
                Canvas.SetTop(bar, chartHeight - barHeight - 20);
                canvas.Children.Add(bar);
                
                var label = new TextBlock
                {
                    Text = item.Label,
                    Foreground = new SolidColorBrush(Colors.White),
                    FontSize = 9,
                    HorizontalAlignment = HorizontalAlignment.Center
                };
                
                Canvas.SetLeft(label, i * (barWidth + 10) + 5);
                Canvas.SetTop(label, chartHeight - 15);
                canvas.Children.Add(label);
                
                var countLabel = new TextBlock
                {
                    Text = item.Count.ToString(),
                    Foreground = new SolidColorBrush(Colors.White),
                    FontSize = 10,
                    HorizontalAlignment = HorizontalAlignment.Center
                };
                
                Canvas.SetLeft(countLabel, i * (barWidth + 10) + 5);
                Canvas.SetTop(countLabel, chartHeight - barHeight - 35);
                canvas.Children.Add(countLabel);
            }
        }
        
        private void RenderTimeAnalysisChart(Canvas canvas)
        {
            canvas.Children.Clear();
            var timeData = _parent.CalendarItems
                .GroupBy(i => i.StartDateTime.Hour)
                .Select(g => new { Hour = g.Key, Count = g.Count() })
                .OrderBy(x => x.Hour)
                .ToList();
                
            if (!timeData.Any()) return;
            
            var maxCount = timeData.Max(x => x.Count);
            var barWidth = (canvas.ActualWidth > 0 ? canvas.ActualWidth : 400) / 24 - 2;
            var chartHeight = canvas.ActualHeight > 0 ? canvas.ActualHeight : 180;
            
            for (int hour = 0; hour < 24; hour++)
            {
                var data = timeData.FirstOrDefault(x => x.Hour == hour);
                var count = data?.Count ?? 0;
                var barHeight = maxCount > 0 ? (count / (double)maxCount) * (chartHeight - 20) : 0;
                
                var bar = new Rectangle
                {
                    Width = barWidth,
                    Height = barHeight,
                    Fill = new SolidColorBrush(Color.FromRgb(52, 199, 89)),
                    Stroke = new SolidColorBrush(Colors.White),
                    StrokeThickness = 0.5
                };
                
                Canvas.SetLeft(bar, hour * (barWidth + 2));
                Canvas.SetTop(bar, chartHeight - barHeight - 15);
                canvas.Children.Add(bar);
                
                if (hour % 4 == 0)
                {
                    var label = new TextBlock
                    {
                        Text = $"{hour}:00",
                        Foreground = new SolidColorBrush(Colors.White),
                        FontSize = 8
                    };
                    
                    Canvas.SetLeft(label, hour * (barWidth + 2));
                    Canvas.SetTop(label, chartHeight - 12);
                    canvas.Children.Add(label);
                }
            }
        }
        
        private void RenderMeetingsPerCategoryChart(Canvas canvas)
        {
            canvas.Children.Clear();
            var data = CategoryAnalysis.Take(10).ToList();
            if (!data.Any()) return;
            
            var maxCount = data.Max(x => x.Count);
            var barWidth = (canvas.ActualWidth > 0 ? canvas.ActualWidth : 400) / data.Count - 10;
            var chartHeight = canvas.ActualHeight > 0 ? canvas.ActualHeight : 280;
            
            for (int i = 0; i < data.Count; i++)
            {
                var item = data[i];
                var barHeight = (item.Count / (double)maxCount) * (chartHeight - 40);
                
                var bar = new Rectangle
                {
                    Width = barWidth,
                    Height = barHeight,
                    Fill = new SolidColorBrush(Color.FromRgb(255, 59, 48)),
                    Stroke = new SolidColorBrush(Colors.White),
                    StrokeThickness = 1
                };
                
                Canvas.SetLeft(bar, i * (barWidth + 10) + 5);
                Canvas.SetTop(bar, chartHeight - barHeight - 20);
                canvas.Children.Add(bar);
                
                var label = new TextBlock
                {
                    Text = item.Category.Length > 8 ? item.Category.Substring(0, 8) + "..." : item.Category,
                    Foreground = new SolidColorBrush(Colors.White),
                    FontSize = 8
                };
                
                Canvas.SetLeft(label, i * (barWidth + 10) + 5);
                Canvas.SetTop(label, chartHeight - 15);
                canvas.Children.Add(label);
            }
        }
        
        private void RenderHoursPerCategoryChart(Canvas canvas)
        {
            canvas.Children.Clear();
            var data = CategoryAnalysis.Take(10).ToList();
            if (!data.Any()) return;
            
            var maxHours = data.Max(x => double.Parse(x.TotalHours));
            var barWidth = (canvas.ActualWidth > 0 ? canvas.ActualWidth : 400) / data.Count - 10;
            var chartHeight = canvas.ActualHeight > 0 ? canvas.ActualHeight : 280;
            
            for (int i = 0; i < data.Count; i++)
            {
                var item = data[i];
                var hours = double.Parse(item.TotalHours);
                var barHeight = maxHours > 0 ? (hours / maxHours) * (chartHeight - 40) : 0;
                
                var bar = new Rectangle
                {
                    Width = barWidth,
                    Height = barHeight,
                    Fill = new SolidColorBrush(Color.FromRgb(175, 82, 222)),
                    Stroke = new SolidColorBrush(Colors.White),
                    StrokeThickness = 1
                };
                
                Canvas.SetLeft(bar, i * (barWidth + 10) + 5);
                Canvas.SetTop(bar, chartHeight - barHeight - 20);
                canvas.Children.Add(bar);
                
                var label = new TextBlock
                {
                    Text = item.Category.Length > 8 ? item.Category.Substring(0, 8) + "..." : item.Category,
                    Foreground = new SolidColorBrush(Colors.White),
                    FontSize = 8
                };
                
                Canvas.SetLeft(label, i * (barWidth + 10) + 5);
                Canvas.SetTop(label, chartHeight - 15);
                canvas.Children.Add(label);
            }
        }

        // DTOs for charts
        public class DayCount
        {
            public string Day { get; set; } = "";
            public int Count { get; set; }
        }

        public class BucketCount
        {
            public string Label { get; set; } = "";
            public int Count { get; set; }
        }
    }
}
