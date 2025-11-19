using Caliburn.Micro;

namespace CalendarAnalyzer.MVVM.ViewModels
{
    public class CustomDashboardViewModel : Screen
    {
        private readonly ShellViewModel _parent;

        public CustomDashboardViewModel(ShellViewModel parent)
        {
            _parent = parent;
        }

        // Add custom dashboard properties and commands here that can reference _parent data if needed
    }
}
