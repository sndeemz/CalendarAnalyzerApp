# Calendar Analyzer - MVVM Edition

A WPF application built with Caliburn.Micro following the MVVM pattern for calendar analysis and meeting insights.

## Architecture

This project follows the MVVM (Model-View-ViewModel) pattern using Caliburn.Micro framework:

```
CalendarAnalyzer.MVVM/
├── Models/              # Data models and entities
│   └── CalendarItem.cs  # Main calendar item model
├── Views/               # XAML views (UI)
│   ├── ShellView.xaml   # Main window view
│   └── ShellView.xaml.cs # View code-behind
├── ViewModels/          # View models (business logic)
│   └── ShellViewModel.cs # Main window view model
├── Services/            # Business services
│   ├── ICalendarService.cs # Service interface
│   └── CalendarService.cs  # Outlook integration service
├── Bootstrapper.cs      # Caliburn.Micro bootstrapper
├── App.xaml            # Application entry point
└── App.xaml.cs         # Application code-behind
```

## Features

- **MVVM Pattern**: Clean separation of concerns with Caliburn.Micro
- **Dark Theme**: Modern dark UI matching the original design
- **Outlook Integration**: Direct integration with Microsoft Outlook
- **Data Export**: Export to Excel, CSV, and JSON formats
- **Real-time Analytics**: Meeting statistics and insights
- **Date Presets**: Quick date range selection
- **Moved Meeting Detection**: Shows meetings on their current date

## Key Components

### Models
- **CalendarItem**: Core data model representing a calendar meeting
- **CategoryAnalysis**: Model for category-based analytics
- **MeetingState**: Enum for meeting states (Active, Cancelled, Moved, etc.)

### ViewModels
- **ShellViewModel**: Main view model handling all business logic
  - Data loading and processing
  - Analytics calculations
  - Export functionality
  - Command handling

### Services
- **ICalendarService**: Interface defining calendar operations
- **CalendarService**: Implementation for Outlook integration
  - Calendar data loading
  - Export functionality
  - Meeting processing logic

### Views
- **ShellView**: Main window with dark theme styling
  - Input controls for date range and email
  - Analytics dashboard
  - Data grid for meeting display
  - Export buttons

## Caliburn.Micro Features Used

- **Screen**: Base class for ViewModels with lifecycle management
- **Property Change Notification**: Automatic UI updates
- **Convention-based Binding**: Automatic view-viewmodel binding
- **Action Messages**: Method binding for UI interactions
- **Dependency Injection**: Service registration and resolution

## Dark Theme

The application maintains the same dark theme as the original:
- Background: `#1e1e1e`
- Surface: `#2d2d30`
- Border: `#3c3c3c`
- Primary: `#0078d4`
- Success: `#16a085`
- Text: `#ffffff`
- Secondary Text: `#969696`

## Usage

1. **Build and Run**:
   ```bash
   dotnet build
   dotnet run
   ```

2. **Load Data**:
   - Enter email address
   - Select date range
   - Click "Load Data"

3. **View Analytics**:
   - Total meetings, hours, average duration
   - Busiest day analysis
   - Category breakdown

4. **Export Data**:
   - Choose format (Excel, CSV, JSON)
   - Click export button
   - Select save location

## Dependencies

- **.NET 8.0**: Target framework
- **Caliburn.Micro 4.0**: MVVM framework
- **Microsoft.Office.Interop.Outlook**: Outlook integration
- **Microsoft.Office.Interop.Excel**: Excel export
- **Newtonsoft.Json**: JSON serialization

## Benefits of MVVM Architecture

- **Testability**: ViewModels can be unit tested independently
- **Maintainability**: Clear separation of UI and business logic
- **Reusability**: ViewModels can be reused with different views
- **Data Binding**: Automatic UI updates when data changes
- **Command Pattern**: Clean handling of user interactions