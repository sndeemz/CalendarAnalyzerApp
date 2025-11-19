using Squirrel;
using System;
using System.Linq;
using System.Threading.Tasks;
using System.Windows;

namespace CalendarAnalyzer.MVVM
{
    public partial class App : Application
    {
        private Bootstrapper? _bootstrapper;

        protected override async void OnStartup(StartupEventArgs e)
        {
            _bootstrapper = new Bootstrapper();
            base.OnStartup(e);
            // Handles install/update/uninstall events
            HandleSquirrelEvents();
            // Auto-update on startup
            await AutoUpdate();
        }
        private void HandleSquirrelEvents()
        {
            // NOTE: if you're using an update URL instead of a local folder,
            // put that URL below too.
            const string updateUrlOrFolder = "https://github.com/sndeemz/CalendarAnalyzerApp";

            try
            {
                using var mgr = new UpdateManager(updateUrlOrFolder);

                SquirrelAwareApp.HandleEvents(
                    onInitialInstall: v => mgr.CreateShortcutForThisExe(),
                    onAppUpdate: v => mgr.CreateShortcutForThisExe(),
                    onAppUninstall: v => mgr.RemoveShortcutForThisExe()
                );
            }
            catch
            {
                // swallow errors, no need to crash startup
            }
        }

        private async Task AutoUpdate()
        {
            const string updateUrlOrFolder = "https://github.com/sndeemz/CalendarAnalyzerApp";

            try
            {
                using var mgr = new UpdateManager(updateUrlOrFolder);

                var updateInfo = await mgr.CheckForUpdate();
                if (!updateInfo.ReleasesToApply.Any())
                    return;

                // Download & apply
                await mgr.DownloadReleases(updateInfo.ReleasesToApply);
                await mgr.ApplyReleases(updateInfo);

                // Restart and switch to new version
                UpdateManager.RestartApp();
            }
            catch
            {
                // Ignore update errors silently (recommended)
            }
        }
    }
}
