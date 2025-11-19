using Squirrel;
using Squirrel.Sources;
using System;
using System.Reflection;
using System.Threading.Tasks;
using System.Windows;

[assembly: AssemblyMetadata("SquirrelAwareVersion", "1")]

namespace CalendarAnalyzer.MVVM
{
    public partial class App : Application
    {
        private Bootstrapper? _bootstrapper;

        protected override void OnStartup(StartupEventArgs e)
        {
            HandleSquirrelEvents();
            _ = Task.Run(AutoUpdate);
            _bootstrapper = new Bootstrapper();
            base.OnStartup(e);
        }

        private void HandleSquirrelEvents()
        {
            try
            {
                SquirrelAwareApp.HandleEvents(
                    onInitialInstall: (SemanticVersion version, IAppTools tools) => tools.CreateShortcutForThisExe(),
                    onAppUpdate: (SemanticVersion version, IAppTools tools) => tools.CreateShortcutForThisExe(),
                    onAppUninstall: (SemanticVersion version, IAppTools tools) => tools.RemoveShortcutForThisExe()
                );
            }
            catch
            {
            }
        }

        private async Task AutoUpdate()
        {
            try
            {
                using var mgr = new UpdateManager(new GithubSource("https://github.com/sndeemz/CalendarAnalyzerApp", "", false));
                var updateInfo = await mgr.CheckForUpdate();
                
                if (updateInfo.ReleasesToApply.Count > 0)
                {
                    await mgr.DownloadReleases(updateInfo.ReleasesToApply);
                    await mgr.ApplyReleases(updateInfo);
                    UpdateManager.RestartApp();
                }
            }
            catch
            {
            }
        }
    }
}