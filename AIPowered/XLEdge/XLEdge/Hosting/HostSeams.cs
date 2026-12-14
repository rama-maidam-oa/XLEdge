using System;
using XLEdge.Contracts;
using XLEdge.Loader.Core;

namespace XLEdge.Hosting
{
    /// <summary>The windows CoreHost needs while it starts or reloads the core (WPF in the add-in, fakes in tests).</summary>
    internal interface IHostUi
    {
        /// <summary>Asks whether to reload although these core windows are open; false cancels the reload.</summary>
        bool ConfirmCloseOpenWindows(string[] titles);

        /// <summary>Shows the reload progress window; may return null when it cannot be shown (the reload goes on).</summary>
        IReloadProgress ShowProgress(string currentVersion, string currentReleaseDate);

        void ShowError(string message, string title);

        /// <summary>An information message owned by Excel (OK only); never throws.</summary>
        void ShowInfo(string message, string title);

        /// <summary>
        /// Keeps Excel's messages flowing on this thread while <paramref name="condition"/> is true, so the core's async work
        /// (e.g. its logout) can run. True when the condition ended, false when <paramref name="timeout"/> passed first.
        /// </summary>
        bool WaitWhile(Func<bool> condition, TimeSpan timeout);
    }

    internal interface IReloadProgress
    {
        /// <summary>Shows a stage (1 closing, 2 finding, 3 loading, 4 done).</summary>
        void ShowStage(string message, int step);

        void SetTarget(string version, string releaseDate);
        void Close();
    }

    /// <summary>The task panes, around a core load or unload (each pane holds a window the core created).</summary>
    internal interface IPaneHost
    {
        /// <summary>Before the core is shut down: asks it to close each pane's content and detaches the windows.</summary>
        void DetachAll(IXLEdgeAddin core);

        /// <summary>After a core has loaded: asks it for each open pane's content again.</summary>
        void AttachAll();
    }

    /// <summary>The shell's session values (IXLEdgeContext.GetSessionValue/SetSessionValue) as CoreHost manages them.</summary>
    internal interface ISessionBag
    {
        /// <summary>Forgets every session value (a core that does not know them is loaded, so they would go stale).</summary>
        void ClearSession();
    }

    /// <summary>What RibbonController needs from the shell (AddinModule in the add-in, a fake in tests).</summary>
    internal interface IShellCommands
    {
        /// <summary>Runs the action later on Excel's thread, after the current call has returned.</summary>
        void Post(System.Action action);

        void RunRibbonAction(string controlId);
        void InvalidateRibbon();
        void InvalidateControl(string ribbonXId);
        void DebugModeChanged(bool enabled);
        void ShowTaskPane();
        void ToggleTaskPane();
        void HideAllTaskPanes();
        bool IsTaskPaneVisible();
        void SetTaskPaneCaption(string caption);
        // The pane of one Excel window (contract 4), keyed by the window handle the pane gives the core.
        IntPtr GetActiveTaskPaneWindow();
        bool GetTaskPaneVisible(IntPtr excelWindow);
        void SetTaskPaneVisible(IntPtr excelWindow, bool visible);
        void SetTaskPaneCaption(IntPtr excelWindow, string caption);
        int GetTaskPaneWidth(IntPtr excelWindow);
        void SetTaskPaneWidth(IntPtr excelWindow, int width);
        // The post-login add-in update check (contract 6).
        string FindNewerAddinRelease(string loginUrl, string loginToken, int timeoutSeconds);
        string FindNewerPartnerAddinRelease(string loginUrl, string loginToken, int timeoutSeconds);
        void ReloadToNewerAddinRelease(bool includePartner);
    }

    /// <summary>Loads and unloads the core (AppDomain loader in the add-in).</summary>
    internal interface ICoreLoader
    {
        IXLEdgeAddin Load(IXLEdgeContext context, ResolvedRelease release);
        /// <summary>False when the core did not unload (within the loader's cap) - it may still hold its files.</summary>
        bool Unload(IXLEdgeContext context);
    }

    /// <summary>Chooses and remembers the release to load (UpdateBootstrapper in the add-in).</summary>
    internal interface IReleaseCatalog
    {
        ResolvedRelease ResolveVersionToLoad(IXLEdgeContext context, string source);
        void RememberLoaded(IXLEdgeContext context, string folderName);
    }

    internal sealed class DomainCoreLoader : ICoreLoader
    {
        private readonly AddinDomainLoader _loader;
        public DomainCoreLoader(AddinDomainLoader loader) { _loader = loader; }
        public IXLEdgeAddin Load(IXLEdgeContext context, ResolvedRelease release) => _loader.Load(context, release);
        public bool Unload(IXLEdgeContext context) => _loader.Unload(context);
    }

    internal sealed class BootstrapperReleaseCatalog : IReleaseCatalog
    {
        private readonly UpdateBootstrapper _bootstrapper;
        public BootstrapperReleaseCatalog(UpdateBootstrapper bootstrapper) { _bootstrapper = bootstrapper; }
        public ResolvedRelease ResolveVersionToLoad(IXLEdgeContext context, string source) => _bootstrapper.ResolveVersionToLoad(context, source);
        public void RememberLoaded(IXLEdgeContext context, string folderName) => _bootstrapper.RememberLoaded(context, folderName);
    }
}
