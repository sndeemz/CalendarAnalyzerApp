using System.Windows;

namespace CalendarAnalyzer.MVVM
{
    public partial class App : Application
    {
        private Bootstrapper? _bootstrapper;

        protected override void OnStartup(StartupEventArgs e)
        {
            _bootstrapper = new Bootstrapper();
            base.OnStartup(e);
        }
    }
}