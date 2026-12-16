using Microsoft.Web.WebView2.Core;
using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Text.Json;
using System.Threading;
using System.Threading.Tasks;
using System.Web;
using XLEdge.Addin.Core.Infrastructure;
using XLEdge.Contracts;
using XLEdge.Helpers;
using XLEdge.Models;
using XLEdge.Utilities;

namespace XLEdge
{
#nullable enable
    /// <summary>
    /// XLEdge 11.1.2's task pane (ADXExcelTaskPane1), in the core: the content of one Excel window's pane. It is a borderless
    /// window holding the WebView2 (WebCtrl), which the shell re-parents into its Add-in Express pane for that Excel window (Stage
    /// 1). The methods below the marker are 11.1.2's, unchanged (CorePortParityTests); this header replaces what they used from
    /// ADXExcelTaskPane - the pane's Visible, Text (caption), Width, Show and Activate act on the shell's pane of this Excel window
    /// (IRibbonController, contract 4), and the shell's AfterTaskPaneShow arrives through <see cref="OnShownByShell"/>. 11.1.2's
    /// BeforeTaskPaneShow and close-button handlers are the shell's (XLEdgeTaskPane: a pane shows only when asked; closing hides).
    /// </summary>
    public partial class ADXExcelTaskPane1 : System.Windows.Forms.Form
    {
        private readonly XLEdgeRibbonHelper _ribbonHelper;
        private readonly SemaphoreSlim _initLock = new SemaphoreSlim(1, 1);
        private Task? _webViewInitTask;
        private bool _isInitialized;
        private bool _webViewEventsHooked;

        private static readonly object _envLock = new object();
        private static Task<CoreWebView2Environment>? _sharedEnvironmentTask;

        private static XLEdgeAppState appState => XLEdgeAppState.Instance;

        private const int WS_EX_TOOLWINDOW = 0x00000080;
        private readonly IntPtr _excelWindow;
        private string _caption = string.Empty;
        private bool _handleCreatedOnce;
        // The origin of the page that completed the login ("excel=Y#Home"): the instance as it really serves (after redirects).
        private string? _homeOrigin;

        /// <summary>The WebView2 (11.1.2's Designer field).</summary>
        internal Microsoft.Web.WebView2.WinForms.WebView2 WebCtrl;

        /// <param name="excelWindow">The Excel window this pane belongs to (the shell's key for its pane).</param>
        internal ADXExcelTaskPane1(IntPtr excelWindow)
        {
            _excelWindow = excelWindow;
            // The content window (Stage 1): borderless, off-screen until the shell embeds it, never activated or in the taskbar.
            FormBorderStyle = System.Windows.Forms.FormBorderStyle.None;
            ShowInTaskbar = false;
            StartPosition = System.Windows.Forms.FormStartPosition.Manual;
            Location = new System.Drawing.Point(-32000, -32000);
            Size = new System.Drawing.Size(400, 600);
            BackColor = System.Drawing.Color.White;
            // 11.1.2's Designer settings for WebCtrl.
            WebCtrl = new Microsoft.Web.WebView2.WinForms.WebView2
            {
                AllowExternalDrop = true,
                DefaultBackgroundColor = System.Drawing.Color.White,
                Dock = System.Windows.Forms.DockStyle.Fill,
                Name = "WebCtrl",
            };
            Controls.Add(WebCtrl);

            // 11.1.2's constructor set this.Text = string.Empty: the caption starts empty (without a call to the shell's pane while
            // the shell is creating it).
            _caption = string.Empty;

            _ribbonHelper = XLEdgeRibbonHelper.Current;

            this.HandleCreated += ADXExcelTaskPane1_HandleCreated;
        }

        /// <summary>The Excel window this pane belongs to.</summary>
        internal IntPtr ExcelWindow => _excelWindow;

        protected override bool ShowWithoutActivation => true;

        protected override System.Windows.Forms.CreateParams CreateParams
        {
            get
            {
                System.Windows.Forms.CreateParams cp = base.CreateParams;
                cp.ExStyle |= WS_EX_TOOLWINDOW;
                return cp;
            }
        }

        /// <summary>
        /// The shell made this window a child of its pane from outside WinForms: a recreated handle would be a new, detached,
        /// visible top-level window, so nothing that recreates it is changed after creation, and a second handle is logged.
        /// </summary>
        protected override void OnHandleCreated(EventArgs e)
        {
            if (_handleCreatedOnce) LogUtility.LogWarn("ADXExcelTaskPane1: the content window was recreated; it is no longer in its pane.");
            _handleCreatedOnce = true;
            base.OnHandleCreated(e);
        }

        // ---- ADXExcelTaskPane members 11.1.2 uses: the shell's pane of this Excel window ---------------------------------------

        private static IRibbonController? ShellPanes => CoreServices.Context?.RibbonController;

        // The shell's panes are Add-in Express's: every call goes to Excel's thread (11.1.2 code may run on a pool thread).
        private static T OnShellPanes<T>(Func<IRibbonController, T> call, T none)
        {
            IRibbonController? shell = ShellPanes;
            return shell == null ? none : ExcelThreadContext.OnExcelThread(() => call(shell));
        }

        /// <summary>Whether the pane is shown (ADX: the pane's Visible); setting it shows or hides the shell's pane.</summary>
        public new bool Visible
        {
            get => OnShellPanes(s => s.GetTaskPaneVisible(_excelWindow), false);
            set => OnShellPanes(s => { s.SetTaskPaneVisible(_excelWindow, value); return true; }, false);
        }

        /// <summary>The pane's caption (ADX: the pane's Text).</summary>
        public new string Text
        {
            get => _caption;
            set
            {
                _caption = value ?? string.Empty;
                string caption = _caption;
                OnShellPanes(s => { s.SetTaskPaneCaption(_excelWindow, caption); return true; }, false);
            }
        }

        /// <summary>The pane's width (ADX: the pane's Width).</summary>
        public new int Width
        {
            get => OnShellPanes(s => s.GetTaskPaneWidth(_excelWindow), 0);
            set => OnShellPanes(s => { s.SetTaskPaneWidth(_excelWindow, value); return true; }, false);
        }

        /// <summary>ADX: shows the pane.</summary>
        public new void Show() => Visible = true;

        /// <summary>ADX: shows the pane and gives it the keyboard.</summary>
        public new void Activate()
        {
            Visible = true;
            try { WebCtrl?.Focus(); }
            catch (Exception ex) { LogUtility.LogDebug($"ADXExcelTaskPane1.Activate: focus failed - {ex.Message}"); }
        }

        /// <summary>The shell's pane was shown (ADX AfterTaskPaneShow, forwarded through AddinEntry.OnTaskPaneShown).</summary>
        internal void OnShownByShell() => ADXExcelTaskPane1_ADXAfterTaskPaneShow(this, EventArgs.Empty);

        /// <summary>
        /// 11.1.2's HookWebViewEvents, with one change: the title-command handler acts only on a page of the logged-in instance
        /// (any page can set document.title, and the pane can be navigated anywhere).
        /// </summary>
        // Stage 4: the async-void WebView2 handlers run counted (ExcelThreadContext.Counted), so a reload waits while they await.
        private EventHandler<CoreWebView2SourceChangedEventArgs>? _countedSourceChanged;
        private EventHandler<object>? _countedTitleChanged;

        private void HookWebViewEvents()
        {
            if (_webViewEventsHooked || WebCtrl?.CoreWebView2 == null)
                return;

            WebCtrl.CoreWebView2.PermissionRequested -= CoreWebView2_PermissionRequested;
            WebCtrl.CoreWebView2.ProcessFailed -= CoreWebView2_ProcessFailed;
            _countedSourceChanged ??= ExcelThreadContext.Counted<CoreWebView2SourceChangedEventArgs>(WebCtrl_SourceChanged);
            _countedTitleChanged ??= ExcelThreadContext.Counted<object>(InstanceDocumentTitleChanged);
            WebCtrl.CoreWebView2.SourceChanged -= _countedSourceChanged;
            WebCtrl.CoreWebView2.SourceChanged -= RememberHomeOrigin;
            WebCtrl.CoreWebView2.DocumentTitleChanged -= _countedTitleChanged;
            WebCtrl.CoreWebView2.WebResourceRequested -= WebView_WebResourceRequested;

            WebCtrl.CoreWebView2.PermissionRequested += CoreWebView2_PermissionRequested;
            WebCtrl.CoreWebView2.ProcessFailed += CoreWebView2_ProcessFailed;
            WebCtrl.CoreWebView2.SourceChanged += _countedSourceChanged;
            WebCtrl.CoreWebView2.SourceChanged += RememberHomeOrigin;
            WebCtrl.CoreWebView2.DocumentTitleChanged += _countedTitleChanged;
            WebCtrl.CoreWebView2.WebResourceRequested += WebView_WebResourceRequested;

            WebCtrl.CoreWebView2.AddWebResourceRequestedFilter("*", CoreWebView2WebResourceContext.All);

            HookSessionEndWatch();

            _webViewEventsHooked = true;
        }

        // ---- OISR-23108: one workbook's session ends -> every workbook logs out ------------------------------------------------
        // The Orbit page's own idle timer runs in each pane on its own. When it runs out it deletes the login token and shows its
        // "Session Expired" box without leaving the page, so the add-in never saw it and the other workbooks stayed logged in.
        // A script in every page reports that; the add-in then runs the Logout button's logout (all panes, GLSense, ribbon).

        internal const string SessionEndedMessage = "xledge:session-ended";

        /// <summary>
        /// Reports, once, a page that deleted its own existing login token and has none 1.5 s later. A login also deletes the
        /// token and stores the new one at once, so it is not reported; a page that navigates away (logout) loses the timer.
        /// </summary>
        internal const string SessionWatchScript =
            "(function(){if(window.__xledgeSessionWatch||!window.chrome||!window.chrome.webview)return;window.__xledgeSessionWatch=true;" +
            "var K='X-Auth-Token',t=null,sent=false;" +
            "function check(){t=null;try{if(!sent&&!window.localStorage.getItem(K)){sent=true;window.chrome.webview.postMessage('" + SessionEndedMessage + "');}}catch(e){}}" +
            "try{var rm=Storage.prototype.removeItem;Storage.prototype.removeItem=function(k){var had=false;" +
            "try{had=this===window.localStorage&&k===K&&this.getItem(K)!==null;}catch(e){}" +
            "var r=rm.apply(this,arguments);if(had){if(t)clearTimeout(t);t=setTimeout(check,1500);}return r;};}catch(e){}})();";

        private void HookSessionEndWatch()
        {
            try
            {
                CoreWebView2 web = WebCtrl.CoreWebView2;
                web.WebMessageReceived -= SessionEndMessageReceived;
                web.WebMessageReceived += SessionEndMessageReceived;
                web.SourceChanged -= SessionEndSourceChanged;
                web.SourceChanged += SessionEndSourceChanged;
                web.NavigationCompleted -= SessionWatchOnNavigationCompleted;
                web.NavigationCompleted += SessionWatchOnNavigationCompleted;
                ExcelThreadContext.Track(AddSessionWatchScriptAsync(web));
            }
            catch (Exception ex) { LogUtility.LogException(ex, "ADXExcelTaskPane1.HookSessionEndWatch"); }
        }

        private static async Task AddSessionWatchScriptAsync(CoreWebView2 web)
        {
            try { await web.AddScriptToExecuteOnDocumentCreatedAsync(SessionWatchScript); }
            catch (Exception ex) { LogUtility.LogException(ex, "ADXExcelTaskPane1: adding the session watch failed"); }
        }

        // A page that loaded before the script was registered gets it here (the script runs only once per page).
        private void SessionWatchOnNavigationCompleted(object sender, CoreWebView2NavigationCompletedEventArgs e)
        {
            try
            {
                if (e.IsSuccess && WebCtrl?.CoreWebView2 != null) ExcelThreadContext.Track(RunSessionWatchAsync(WebCtrl.CoreWebView2));
            }
            catch (Exception ex) { LogUtility.LogDebug($"ADXExcelTaskPane1: session watch not added after navigation - {ex.Message}"); }
        }

        private static async Task RunSessionWatchAsync(CoreWebView2 web)
        {
            try { await web.ExecuteScriptAsync(SessionWatchScript); }
            catch (Exception ex) { LogUtility.LogDebug($"ADXExcelTaskPane1: session watch not added after navigation - {ex.Message}"); }
        }

        private void SessionEndMessageReceived(object sender, CoreWebView2WebMessageReceivedEventArgs e)
        {
            string message;
            try { message = e.TryGetWebMessageAsString(); }
            catch (ArgumentException) { return; } // not a string: some other message of the page
            if (message != SessionEndedMessage) return;
            OnSessionEnd(message, e.Source);
        }

        private void SessionEndSourceChanged(object sender, CoreWebView2SourceChangedEventArgs e) =>
            OnSessionEnd(null, WebCtrl?.CoreWebView2?.Source ?? string.Empty);

        private void OnSessionEnd(string? message, string source)
        {
            try
            {
                if (!appState.IsLoginCompleted || !EndsTheSession(message, source, appState.LoginUrl, _homeOrigin)) return;
                LogUtility.LogInfo($"ADXExcelTaskPane1: the session ended in this workbook's pane ({(message != null ? "page logged out" : source)}) - logging out every workbook.");
                XLEdge.AddinModule.CurrentInstance?.LogoffOnSessionEnded();
            }
            catch (Exception ex) { LogUtility.LogException(ex, "ADXExcelTaskPane1.OnSessionEnd"); }
        }

        /// <summary>
        /// True when the instance's page in a pane shows that the session ended: the page reported its token gone
        /// (<paramref name="message"/> = <see cref="SessionEndedMessage"/>, not from a logout page the add-in itself opened), or,
        /// with no message, the page went to the instance's "session expired" / "invalid session" address.
        /// </summary>
        internal static bool EndsTheSession(string? message, string source, string loginUrl, string? homeOrigin = null)
        {
            if (!IsInstancePage(source, loginUrl, homeOrigin)) return false;
            bool logoutPage = source.IndexOf("loggedout=true", StringComparison.OrdinalIgnoreCase) >= 0 ||
                              source.IndexOf("applogout", StringComparison.OrdinalIgnoreCase) >= 0;
            if (message != null) return message == SessionEndedMessage && !logoutPage;
            return source.IndexOf("sessionExpired=true", StringComparison.OrdinalIgnoreCase) >= 0 ||
                   source.IndexOf("invalidsession=true", StringComparison.OrdinalIgnoreCase) >= 0;
        }

        private void RememberHomeOrigin(object sender, CoreWebView2SourceChangedEventArgs e)
        {
            try
            {
                string source = WebCtrl?.CoreWebView2?.Source ?? string.Empty;
                if (source.Contains("excel=Y#Home") && Uri.TryCreate(source, UriKind.Absolute, out Uri? home)) _homeOrigin = home.GetLeftPart(UriPartial.Authority);
            }
            catch (Exception ex) { LogUtility.LogException(ex, "ADXExcelTaskPane1.RememberHomeOrigin"); }
        }

        private void InstanceDocumentTitleChanged(object sender, object e)
        {
            string source = WebCtrl?.CoreWebView2?.Source ?? string.Empty;
            if (!IsInstancePage(source, appState.LoginUrl, _homeOrigin))
            {
                LogUtility.LogWarn($"ADXExcelTaskPane1: title of a page outside the instance ignored ({source}).");
                return;
            }
            WebView_DocumentTitleChanged(sender, e);
        }

        /// <summary>
        /// True when <paramref name="source"/> is a page of the instance: the origin of <paramref name="loginUrl"/>, the same host
        /// over https (an http address the server redirects), or <paramref name="homeOrigin"/> - where the login really completed.
        /// </summary>
        internal static bool IsInstancePage(string source, string loginUrl, string? homeOrigin = null)
        {
            if (!Uri.TryCreate(source, UriKind.Absolute, out Uri? page)) return false;
            string origin = page.GetLeftPart(UriPartial.Authority);
            if (!string.IsNullOrEmpty(homeOrigin) && string.Equals(origin, homeOrigin, StringComparison.OrdinalIgnoreCase)) return true;
            if (!Uri.TryCreate(loginUrl, UriKind.Absolute, out Uri? instance)) return false;
            if (string.Equals(origin, instance.GetLeftPart(UriPartial.Authority), StringComparison.OrdinalIgnoreCase)) return true;
            return instance.Scheme == Uri.UriSchemeHttp && page.Scheme == Uri.UriSchemeHttps && page.IsDefaultPort &&
                   string.Equals(page.Host, instance.Host, StringComparison.OrdinalIgnoreCase);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                try { WebCtrl?.Dispose(); }
                catch (Exception ex) { LogUtility.LogException(ex, "ADXExcelTaskPane1: disposing the WebView2 failed"); }
                // _initLock is not disposed: a start-up still running on a pool thread may be inside WaitAsync/Release (it holds no
                // wait handle, so the GC reclaims it).
            }
            base.Dispose(disposing);
        }

        // ---- XLEdge 11.1.2 (ADXExcelTaskPane1.cs), unchanged ------------------------------------------------------------------

        private void ADXExcelTaskPane1_HandleCreated(object sender, EventArgs e)
        {
            SafeFireAndForget(async () =>
            {
                using (new LogUtility.LogScope("WebView2 Initialization"))
                {
                    try
                    {
                        await EnsureWebViewInitializedAsync();
                        await NavigateToLoginUrlAsync();
                    }
                    catch (Exception ex)
                    {
                        LogUtility.LogException(ex, "Failed to initialize WebView2");
                    }
                }
            }, "Error initializing WebView2 on HandleCreated");
        }

        private void ADXExcelTaskPane1_ADXAfterTaskPaneShow(object sender, EventArgs e)
        {
            using (new LogUtility.LogScope("ADXExcelTaskPane1.AfterTaskPaneShow"))
            {
                try
                {
                    // Matches VB.NET's own AfterTaskPaneShow handler, which just forces Me.Width = 500
                    // once on first show and does nothing DPI/resize-aware beyond that - ported the
                    // same way, at 530px instead of VB's 500 per Rama's request.
                    const int TargetWidthPx = 530;
                    LogUtility.LogDebug($"AfterTaskPaneShow: pane size before: {this.Width}x{this.Height}");

                    if (this.Width < TargetWidthPx)
                    {
                        this.Width = TargetWidthPx;
                    }

                    XLEdgeAppState.Instance.EdgePaneShown = false;
                    _ = RefreshLoginNavigationAsync();
                    LogUtility.LogDebug($"AfterTaskPaneShow: pane size after: {this.Width}x{this.Height}");
                }
                catch (Exception ex)
                {
                    LogUtility.LogException(ex, "Error in AfterTaskPaneShow");
                }
            }
        }

        public void HidePaneSafe()
        {
            try
            {
                if (this.IsDisposed)
                {
                    return;
                }

                if (this.InvokeRequired)
                {
                    this.Invoke(new Action(HidePaneSafe));
                    return;
                }

                this.Visible = false;
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, "Failed to hide ADXExcelTaskPane1 safely.");
            }
        }

        public void RefreshWebViewHeight()
        {
            // No-op: WebCtrl is a native Dock=Fill child, so it always fills the pane's client area
            // exactly - there is no separate height calculation to redo. Kept as a public no-op
            // rather than removed so every existing call site (RefreshListObjectAsync, etc.) keeps
            // compiling unchanged.
        }

        private Task RunOnUIAsync(Action action)
        {
            if (this.IsDisposed)
            {
                return Task.CompletedTask;
            }

            if (!this.InvokeRequired)
            {
                action();
                return Task.CompletedTask;
            }

            var tcs = new TaskCompletionSource<bool>();
            try
            {
                this.BeginInvoke(new Action(() =>
                {
                    try { action(); tcs.TrySetResult(true); }
                    catch (Exception ex) { tcs.TrySetException(ex); }
                }));
            }
            catch (Exception ex)
            {
                tcs.TrySetException(ex);
            }

            return tcs.Task;
        }

        private Task RunOnUIAsync(Func<Task> func)
        {
            if (this.IsDisposed)
            {
                return Task.CompletedTask;
            }

            if (!this.InvokeRequired)
            {
                return func();
            }

            var tcs = new TaskCompletionSource<bool>();
            try
            {
                this.BeginInvoke(new Action(async () =>
                {
                    try { await func(); tcs.TrySetResult(true); }
                    catch (Exception ex) { tcs.TrySetException(ex); }
                }));
            }
            catch (Exception ex)
            {
                tcs.TrySetException(ex);
            }

            return tcs.Task;
        }

        private Task<T> RunOnUIAsync<T>(Func<T> func)
        {
            if (this.IsDisposed)
            {
                // Disposed short-circuit only: the returned default(T) is never actually observed
                // by any caller (they all check IsDisposed/return early themselves too), so the
                // null-forgiving operator here just silences the generic-T nullable warning rather
                // than changing this helper's nullability contract for every call site.
                return Task.FromResult(default(T)!);
            }

            if (!this.InvokeRequired)
            {
                return Task.FromResult(func());
            }

            var tcs = new TaskCompletionSource<T>();
            try
            {
                this.BeginInvoke(new Action(() =>
                {
                    try { tcs.TrySetResult(func()); }
                    catch (Exception ex) { tcs.TrySetException(ex); }
                }));
            }
            catch (Exception ex)
            {
                tcs.TrySetException(ex);
            }

            return tcs.Task;
        }

        private Task<T> RunOnUIAsync<T>(Func<Task<T>> func)
        {
            if (this.IsDisposed)
            {
                // Same reasoning as the Func<T> overload above.
                return Task.FromResult(default(T)!);
            }

            if (!this.InvokeRequired)
            {
                return func();
            }

            var tcs = new TaskCompletionSource<T>();
            try
            {
                this.BeginInvoke(new Action(async () =>
                {
                    try { tcs.TrySetResult(await func()); }
                    catch (Exception ex) { tcs.TrySetException(ex); }
                }));
            }
            catch (Exception ex)
            {
                tcs.TrySetException(ex);
            }

            return tcs.Task;
        }

        private static void SafeFireAndForget(Func<Task> taskFactory, string context)
        {
            // Twin (Stage 4): tracked, so the core counts as busy - a reload waits - while the work runs.
            // Twin (04-Nov-2026, GLSense AIPowered "Excel stays running after close"): started on Excel's thread under
            // ExcelThreadContext, not Task.Run. A report, download or the WebView2 start-up begun here used to run on a pool (MTA)
            // thread, and its Excel calls left cross-apartment references that keep EXCEL.EXE running after Excel is closed. Its
            // awaits now resume on Excel's thread, as the ribbon's handlers do.
            Task? work = ExcelThreadContext.OnExcelThread(() =>
            {
                Task? started = null;
                ExcelThreadContext.Run(() => started = RunLogged(taskFactory, context));
                return started;
            });
            ExcelThreadContext.Track(work);
        }

        private static async Task RunLogged(Func<Task> taskFactory, string context)
        {
            try
            {
                await taskFactory();
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, context);
            }
        }

        private async Task EnsureWebViewInitializedAsync()
        {
            if (this.IsDisposed)
            {
                throw new ObjectDisposedException(nameof(ADXExcelTaskPane1));
            }

            if (_isInitialized && await RunOnUIAsync(() => WebCtrl?.CoreWebView2 != null))
            {
                return;
            }

            await _initLock.WaitAsync();
            try
            {
                if (_isInitialized && await RunOnUIAsync(() => WebCtrl?.CoreWebView2 != null))
                {
                    return;
                }

                if (_webViewInitTask == null)
                {
                    _webViewInitTask = InitializeWebViewInternalAsync();
                }
            }
            finally
            {
                _initLock.Release();
            }

            try
            {
                await _webViewInitTask;
            }
            catch
            {
                _webViewInitTask = null;
                throw;
            }
        }

        private static Task<CoreWebView2Environment> GetOrCreateSharedEnvironmentAsync()
        {
            lock (_envLock)
            {
                if (_sharedEnvironmentTask == null)
                {
                    _sharedEnvironmentTask = CreateSharedEnvironmentAsync();
                }
                return _sharedEnvironmentTask;
            }
        }

        private static async Task<CoreWebView2Environment> CreateSharedEnvironmentAsync()
        {
            try
            {
                string logDir = XLEdgeAppPaths.BrowserLogsFolder;
                DirectoryInfo di = new DirectoryInfo(logDir);
                if (!di.Exists)
                    di.Create();

                var envOptions = new CoreWebView2EnvironmentOptions
                {
                    AllowSingleSignOnUsingOSPrimaryAccount = true
                };

                return await CoreWebView2Environment.CreateAsync(
                    browserExecutableFolder: null,
                    userDataFolder: di.FullName,
                    options: envOptions);
            }
            catch
            {
                lock (_envLock)
                {
                    _sharedEnvironmentTask = null;
                }
                throw;
            }
        }

        private async Task InitializeWebViewInternalAsync()
        {
            await RunOnUIAsync(async () =>
            {
                var env = await GetOrCreateSharedEnvironmentAsync();

                if (WebCtrl == null)
                    throw new InvalidOperationException("WebCtrl is null.");

                WebCtrl.CoreWebView2InitializationCompleted -= WebView_CoreWebView2InitializationCompleted;
                WebCtrl.CoreWebView2InitializationCompleted += WebView_CoreWebView2InitializationCompleted;

                await WebCtrl.EnsureCoreWebView2Async(env);

                HookWebViewEvents();

                WebCtrl.CoreWebView2.Settings.AreDevToolsEnabled = true;

                var version = WebCtrl.CoreWebView2.Environment.BrowserVersionString;
                LogUtility.LogDebug($"WebView2 BrowserVersion={version}");

                _isInitialized = true;
            });
        }

        private async Task NavigateToLoginUrlAsync()
        {
            try
            {
                await EnsureWebViewInitializedAsync();

                string loginUrl = appState.LoginUrl;
                if (string.IsNullOrWhiteSpace(loginUrl))
                {
                    LogUtility.LogWarn("Login URL is empty, cannot navigate");
                    return;
                }

                string urlNavigate = appState.LoginFromGLSense
                    ? $"{loginUrl}/web/public/excel-auth-redirect"
                    : $"{loginUrl}?excel=Y";

                await RunOnUIAsync(() =>
                {
                    if (WebCtrl == null)
                        return;

                    WebCtrl.Visible = true;
                    WebCtrl.Source = new Uri(urlNavigate);

                    SetPaneCaption(appState.LoginUrl);
                });

                LogUtility.LogDebug($"Navigating to: {urlNavigate}");
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, "Error navigating to login URL");
            }
        }

        public async Task<bool> LogoutAsync(string loginUrl, CancellationToken token)
        {
            if (string.IsNullOrWhiteSpace(loginUrl))
            {
                LogUtility.LogWarn("LogoutAsync skipped because loginUrl is empty.");
                return false;
            }

            try
            {
                return await RunOnUIAsync(async () =>
                {
                    if (WebCtrl == null || WebCtrl.CoreWebView2 == null)
                    {
                        LogUtility.LogWarn("WebCtrl/CoreWebView2 is not ready for logout - skipping (nothing to log out of).");
                        return false;
                    }

                    string navUrl = $"{loginUrl.TrimEnd('/')}/web/secure/applogout";
                    var tcs = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
                    EventHandler<CoreWebView2NavigationCompletedEventArgs>? handler = null;

                    handler = (s, e) =>
                    {
                        try
                        {
                            WebCtrl.CoreWebView2.NavigationCompleted -= handler;
                        }
                        catch (Exception ex)
                        {
                            LogUtility.LogDebug($"{nameof(LogoutAsync)}: failed to unsubscribe NavigationCompleted handler - {ex.Message}");
                        }

                        tcs.TrySetResult(e.IsSuccess);
                    };

                    try
                    {
                        token.ThrowIfCancellationRequested();

                        WebCtrl.CoreWebView2.NavigationCompleted += handler;
                        WebCtrl.Source = new Uri(navUrl);

                        Task completed = await Task.WhenAny(tcs.Task, Task.Delay(TimeSpan.FromSeconds(10), token));
                        if (completed != tcs.Task)
                        {
                            try
                            {
                                WebCtrl.CoreWebView2.NavigationCompleted -= handler;
                            }
                            catch (Exception ex)
                            {
                                LogUtility.LogDebug($"{nameof(LogoutAsync)}: failed to unsubscribe NavigationCompleted handler after timeout - {ex.Message}");
                            }

                            LogUtility.LogWarn("Logout navigation timeout or cancelled.");
                            token.ThrowIfCancellationRequested();
                            return false;
                        }

                        return await tcs.Task;
                    }
                    catch (OperationCanceledException)
                    {
                        try
                        {
                            WebCtrl.CoreWebView2.NavigationCompleted -= handler;
                        }
                        catch (Exception ex)
                        {
                            LogUtility.LogWarn($"Logout navigation cancelled; also failed to unsubscribe NavigationCompleted handler - {ex.Message}");
                        }

                        throw;
                    }
                    catch (Exception ex)
                    {
                        try
                        {
                            WebCtrl.CoreWebView2.NavigationCompleted -= handler;
                        }
                        catch (Exception unsubEx)
                        {
                            LogUtility.LogDebug($"{nameof(LogoutAsync)}: failed to unsubscribe NavigationCompleted handler after exception - {unsubEx.Message}");
                        }

                        LogUtility.LogException(ex, "Exception during logout navigation.");
                        return false;
                    }
                });
            }
            catch (OperationCanceledException)
            {
                LogUtility.LogWarn("LogoutAsync cancelled.");
                throw;
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, "Failed to logout in ADXExcelTaskPane1.LogoutAsync");
                return false;
            }
        }

        public async Task ExecuteScriptAsync(string script)
        {
            if (string.IsNullOrWhiteSpace(script))
            {
                return;
            }

            try
            {
                await EnsureWebViewInitializedAsync();

                await RunOnUIAsync(async () =>
                {
                    if (WebCtrl?.CoreWebView2 == null)
                    {
                        LogUtility.LogWarn("ExecuteScriptAsync skipped - WebCtrl/CoreWebView2 is not ready.");
                        return;
                    }

                    try
                    {
                        await WebCtrl.CoreWebView2.ExecuteScriptAsync(script);
                    }
                    catch (Exception ex)
                    {
                        LogUtility.LogException(ex, "ExecuteScriptAsync failed.");
                    }
                });
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, "Failed to execute script in ADXExcelTaskPane1.ExecuteScriptAsync");
            }
        }

        private void CoreWebView2_PermissionRequested(object sender, CoreWebView2PermissionRequestedEventArgs e)
        {
            using (new LogUtility.LogScope("CoreWebView2_PermissionRequested"))
            {
                try
                {
                    LogUtility.LogDebug($"Permission requested: Kind={e.PermissionKind}, Uri={e.Uri}");

                    switch (e.PermissionKind)
                    {
                        case CoreWebView2PermissionKind.Microphone:
                        case CoreWebView2PermissionKind.Camera:
                        case CoreWebView2PermissionKind.Geolocation:
                        case CoreWebView2PermissionKind.MidiSystemExclusiveMessages:
                        case CoreWebView2PermissionKind.ClipboardRead:
                            e.State = CoreWebView2PermissionState.Allow;
                            e.Handled = true;
                            break;

                        default:
                            e.State = CoreWebView2PermissionState.Deny;
                            e.Handled = true;
                            LogUtility.LogWarn($"Permission denied: {e.PermissionKind}");
                            break;
                    }
                }
                catch (Exception ex)
                {
                    LogUtility.LogException(ex, "PermissionRequested handler error");
                    e.State = CoreWebView2PermissionState.Deny;
                    e.Handled = true;
                }
            }
        }

        private void CoreWebView2_ProcessFailed(object sender, CoreWebView2ProcessFailedEventArgs e)
        {
            LogUtility.LogWarn($"WebView2 process failed. Kind={e.ProcessFailedKind}");
        }

        private async void WebCtrl_SourceChanged(object sender, CoreWebView2SourceChangedEventArgs e)
        {
            try
            {
                await RunOnUIAsync(async () =>
                {
                    using (new LogUtility.LogScope("WebCtrl_SourceChanged"))
                    {
                        string sourceUrl = WebCtrl?.Source?.ToString() ?? string.Empty;

                        if (sourceUrl.Contains("excel=Y#Home"))
                        {
                            appState.IsLoginCompleted = true;

                            HandleExcelHomeSource();
                            await ProcessCookiesAsync();
                            UpdateDialogLauncherState();

                            _ribbonHelper.SetControlCaption("RibEdgeLogout", appState.LoginUrlName);

                            try
                            {
                                // Login -> add-in update check -> broadcast. Yes reloads (the shell logs out first): no broadcast then.
                                if (!await CheckForAddinUpdateAsync())
                                    await ProcessBroadcastMessagesAsync();
                            }
                            catch (Exception ex)
                            {
                                LogUtility.LogException(ex, "Error in ProcessBroadcastMessagesAsync");
                            }

                            SyncLoginToGLSense();
                            UpdateExcelTabLabel();

                            try
                            {
                                await ReportGenerator.ReleaseKeyboardFocusFromTaskPaneAsync();
                            }
                            catch (Exception ex)
                            {
                                LogUtility.LogException(ex, "Failed to release focus to Excel after login");
                            }

                            return;
                        }

                        if (sourceUrl.Contains("loggedout=true") || sourceUrl.Contains("applogout"))
                        {
                            SetPaneCaption(string.Empty);

                            appState.IsLoginCompleted = false;

                            _ribbonHelper.SetControlCaption("RibEdgeLogin", "Login");

                            if (WebCtrl != null)
                                WebCtrl.Source = new Uri("about:blank");
                        }
                    }
                });
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, "Error in WebCtrl_SourceChanged");
            }
        }

        private void HandleExcelHomeSource()
        {
            _ribbonHelper.ApplyState("LoggedIn");
        }

        private async Task ProcessCookiesAsync()
        {
            if (!string.IsNullOrEmpty(appState.LoginToken) || appState.LoginFromGLSense)
                return;

            try
            {
                await EnsureWebViewInitializedAsync();

                string currentUrl = await RunOnUIAsync(() => WebCtrl?.Source?.ToString() ?? string.Empty);
                if (string.IsNullOrWhiteSpace(currentUrl))
                    return;

                List<CoreWebView2Cookie> cookies = await RunOnUIAsync(async () =>
                    await WebCtrl.CoreWebView2.CookieManager.GetCookiesAsync(currentUrl));

                for (int i = 0; i < cookies.Count; i++)
                {
                    if (string.IsNullOrEmpty(cookies[i].Name))
                        continue;

                    string upperCookieName = cookies[i].Name.ToUpperInvariant();

                    if (upperCookieName == "XL-AUTH-TOKEN" || upperCookieName == "ORB-AUTH-TOKEN")
                    {
                        appState.LoginToken = cookies[i].Value;
                    }
                    else if (upperCookieName == "X-ORB-USERNAME")
                    {
                        appState.LoginUserName = HttpUtility.UrlDecode(cookies[i].Value) ?? string.Empty;
                    }
                }
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, "Error in ProcessCookiesAsync");
            }
        }

        private void UpdateDialogLauncherState()
        {
            bool enableLauncher = !string.IsNullOrEmpty(appState.LoginUserName);
            _ribbonHelper.SetControlEnabled("RibEdgeDialogBoxLauncher", enableLauncher);
        }

        // Previously showed the broadcast message via the pane-embedded AppOverlay (ShowInfoAsync).
        // Uses MessageFunctions.XLEdgeMessage - the app's existing standalone one-off-message window
        // (the C# port of VB's XLEdgeMsgDisplay) - matching VB.NET's own pattern instead of drawing
        // anything inside the pane's own control tree.
        /// <summary>
        /// Asks the shell (contract 6) for a newer XLEdge release - and GLSense's, when it is installed too - and offers one
        /// prompt (both: "Update both" / "Update XLEdge only" / "Not now"). True when a reload was chosen (the shell then
        /// downloads, logs out and reloads - GLSense first when included). Never throws and shows nothing on failure: the check is only
        /// logged, so the login goes on. Skipped as the broadcast is (a GLSense-synced login, a repeat of the same login).
        /// </summary>
        private async Task<bool> CheckForAddinUpdateAsync()
        {
            try
            {
                IRibbonController? shell = ShellPanes;
                if (shell == null ||
                    string.IsNullOrEmpty(appState.LoginUrl) ||
                    _ribbonHelper.GetControlCaption("RibEdgeLogin") == appState.LoginUrl.Trim() ||
                    string.IsNullOrWhiteSpace(appState.LoginToken) ||
                    appState.LoginFromGLSense)
                {
                    return false;
                }

                string loginUrl = appState.LoginUrl.Trim(), loginToken = appState.LoginToken;
                // Off this thread and at the same time: XLEdge and - when it is installed too - GLSense (each up to 10 s).
                Task<string?> ownTask = Task.Run(() => AskShell(() => shell.FindNewerAddinRelease(loginUrl, loginToken, 10), "XLEdge"));
                Task<string?> partnerTask = Task.Run(() => AskShell(() => shell.FindNewerPartnerAddinRelease(loginUrl, loginToken, 10), "GLSense"));
                string? xledge = await ownTask, glsense = await partnerTask;
                bool hasOwn = !string.IsNullOrEmpty(xledge), hasPartner = !string.IsNullOrEmpty(glsense);
                if (!hasOwn && !hasPartner) return false;

                bool includePartner;
                if (hasOwn && hasPartner)
                {
                    var answer = MessageFunctions.XLEdgeMessage(
                        $"Add-in updates are available:{Environment.NewLine}" +
                        $"    XLEdge {xledge}{Environment.NewLine}" +
                        $"    GLSense {glsense}{Environment.NewLine}{Environment.NewLine}" +
                        "\"Update both\" reloads XLEdge and GLSense. \"Update XLEdge only\" reloads XLEdge; GLSense stays on its current version.",
                        System.Windows.Forms.MessageBoxIcon.Question,
                        System.Windows.Forms.MessageBoxButtons.YesNoCancel,
                        new[] { "Update both", "Update XLEdge only", "Not now" });
                    if (answer != System.Windows.MessageBoxResult.Yes && answer != System.Windows.MessageBoxResult.No)
                    {
                        LogUtility.LogInfo($"Post-login update check: the user chose not to update (XLEdge {xledge}, GLSense {glsense}).");
                        return false;
                    }
                    includePartner = answer == System.Windows.MessageBoxResult.Yes;
                }
                else
                {
                    string product = hasOwn ? $"XLEdge {xledge}" : $"GLSense {glsense}";
                    var answer = MessageFunctions.XLEdgeMessage(
                        $"Add-in updates are available ({product}).{Environment.NewLine}Do you wish to reload the add-in?",
                        System.Windows.Forms.MessageBoxIcon.Question,
                        System.Windows.Forms.MessageBoxButtons.YesNo);
                    if (answer != System.Windows.MessageBoxResult.Yes)
                    {
                        LogUtility.LogInfo($"Post-login update check: the user chose not to reload into {product}.");
                        return false;
                    }
                    includePartner = hasPartner;
                }

                LogUtility.LogInfo($"Post-login update check: reloading{(hasOwn ? $" XLEdge {xledge}" : "")}{(includePartner ? $" GLSense {glsense}" : "")}.");
                shell.ReloadToNewerAddinRelease(includePartner);
                return true;
            }
            catch (Exception ex)
            {
                LogUtility.LogWarn($"Post-login update check skipped - login continues: {ex.GetType().Name}: {ex.Message}");
                return false;
            }
        }

        private static string? AskShell(Func<string?> check, string product)
        {
            try { return check(); }
            catch (Exception ex)
            {
                LogUtility.LogDebug($"Post-login update check: {product} not checked ({ex.GetType().Name}: {ex.Message}).");
                return null;
            }
        }

        private async Task ProcessBroadcastMessagesAsync()
        {
            if (string.IsNullOrEmpty(appState.LoginUrl) ||
                _ribbonHelper.GetControlCaption("RibEdgeLogin") == appState.LoginUrl.Trim() ||
                string.IsNullOrWhiteSpace(appState.LoginToken) ||
                appState.LoginFromGLSense)
            {
                return;
            }

            using var cts = new CancellationHelper();

            string apiUrl = appState.LoginUrl.Trim() + "/web/secure/get-broadcast-msg";
            var broadcastMsg = await BroadcastMessageFromApi(apiUrl, cts.GetToken());

            if (!string.IsNullOrWhiteSpace(broadcastMsg))
            {
                MessageFunctions.XLEdgeMessage(broadcastMsg, System.Windows.Forms.MessageBoxIcon.Information);
            }
        }

        internal static async Task<string> BroadcastMessageFromApi(string apiUrl, CancellationToken ct)
        {
            try
            {
                string rawResponse = await FetchApiResponseAsync(apiUrl, ct);

                // OISR-22777: the raw get-broadcast-msg JSON as received, to check what the server
                // actually sent (message text, line breaks, types). Debug mode only.
                LogUtility.LogDebug(string.IsNullOrEmpty(rawResponse)
                    ? "BroadcastMessageFromApi: get-broadcast-msg returned an empty response."
                    : $"BroadcastMessageFromApi: get-broadcast-msg response ({rawResponse.Length} chars): {rawResponse}");

                if (string.IsNullOrWhiteSpace(rawResponse))
                    return string.Empty;

                return FormatBroadcastMessages(rawResponse);
            }
            catch (OperationCanceledException ex)
            {
                LogUtility.LogWarn(ex.Message);
                return string.Empty;
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex);
                return string.Empty;
            }
        }

        private static async Task<string> FetchApiResponseAsync(string apiUrl, CancellationToken ct)
        {
            try
            {
                return await ApiHelper.ServerAPI(apiUrl, "Form", "", "POST", ct);
            }
            catch (OperationCanceledException ex)
            {
                LogUtility.LogWarn(ex.Message);
                return string.Empty;
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, $"Error fetching broadcast messages from {apiUrl}: {ex.Message}");
                return string.Empty;
            }
        }

        private static string FormatBroadcastMessages(string rawResponse)
        {
            try
            {
                var result = ApiResponseHelper.Parse<List<BroadcastMessage>>(rawResponse, JsonGlobals.Options);

                if (!result.IsSuccess)
                {
                    LogUtility.LogWarn($"Broadcast parsing failed: {result.ErrorMessage}");
                    return string.Empty;
                }

                if (result.Value == null || result.Value.Count == 0)
                    return string.Empty;

                return BuildMessageString(result.Value);
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, "Error processing broadcast messages.");
                return string.Empty;
            }
        }

        private static string BuildMessageString(List<BroadcastMessage> messages)
        {
            if (messages == null || messages.Count == 0)
                return string.Empty;

            var sb = new StringBuilder();

            for (int i = 0; i < messages.Count; i++)
            {
                var msg = messages[i];

                sb.Append(i + 1)
                  .Append(".) ")
                  .Append(msg.MsgType ?? "Info")
                  .Append(" : ")
                  .Append((msg.Message ?? string.Empty).TrimEnd());

                // OISR-22777: a message can span several lines, so a single line break made the
                // next "N.) TYPE" line look like part of the previous message. A blank line between
                // messages separates them; TrimEnd stops a message that ends with its own line
                // break from producing a double gap.
                if (i < messages.Count - 1)
                    sb.AppendLine().AppendLine();
            }

            return sb.ToString();
        }

        private void SyncLoginToGLSense()
        {
            try
            {
                XLEdge.AddinModule.CurrentInstance?.NotifyGLSenseOfLogin(appState.LoginToken, appState.LoginUrl, appState.LoginUserName);
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, "Error in SyncLoginToGLSense");
            }
        }

        private static void UpdateExcelTabLabel()
        {
            try
            {
                ProgressCoordinator.UpdateRibbonLoginStatus();
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, nameof(UpdateExcelTabLabel));
            }
        }

        private async void WebView_CoreWebView2InitializationCompleted(object sender, CoreWebView2InitializationCompletedEventArgs e)
        {
            try
            {
                if (!e.IsSuccess)
                    return;

                await RunOnUIAsync(() =>
                {
                    if (WebCtrl?.CoreWebView2 == null)
                        return;

                    HookWebViewEvents();

                    string loginUrl = appState.LoginUrl;

                    if (this.Visible)
                    {
                        if (appState.LoginFromGLSense)
                        {
                            WebCtrl.Source = new Uri(loginUrl + "/web/public/excel-auth-redirect");
                        }
                        else if (!string.IsNullOrEmpty(loginUrl))
                        {
                            WebCtrl.Source = new Uri(loginUrl + "?excel=Y");
                        }
                    }
                });
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, "Error in WebView_CoreWebView2InitializationCompleted");
            }
        }

        private void WebView_WebResourceRequested(object sender, CoreWebView2WebResourceRequestedEventArgs e)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(appState.LoginToken))
                    return;

                e.Request.Headers.SetHeader("Authorization", "Bearer " + appState.LoginToken);
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, "Error in WebResourceRequested handler");
                LogUtility.LogDebug($"Web resource requested: {e.Request.Uri}");
            }
        }

        // Report-generation calls pass useWaitWindow: true instead of an AppOverlay reference, so
        // ReportGenerator shows its own already-existing standalone XLEdgeWaitWindow - the same
        // convention AddinModule.cs's own drilldown call site already used
        // (CreateReportFromTitleAsync(childTitle, useWaitWindow: true, ...)).
        private async void WebView_DocumentTitleChanged(object sender, object e)
        {
            try
            {
                string title = WebCtrl?.CoreWebView2?.DocumentTitle ?? string.Empty;
                LogUtility.LogDebug($"Document title changed: {title}");

                if (string.IsNullOrWhiteSpace(title) || !title.Contains("|"))
                {
                    return;
                }

                string[] parts = title.Split('|');
                string command = parts.Length > 0 ? parts[0] : string.Empty;

                switch (command)
                {
                    case "EdgeWorkbook":
                        {
                            string? runIds = await FetchWorkbookRerunIdsAsync();
                            if (!string.IsNullOrWhiteSpace(runIds))
                            {
                                if (IsCellInEditModeAndWarn())
                                {
                                    break;
                                }

                                SafeFireAndForget(
                                    () => XLEdge.Helpers.ReportGenerator.CreateMultiDataReportsAsync(runIds, useWaitWindow: true),
                                    "Handle EdgeWorkbook (MultiData) document title change");
                            }
                            break;
                        }

                    case "Process":
                    case "Edge":
                        if (parts.Length >= 5 && parts[4] == "XLSX")
                        {
                            string processId = parts.Length > 1 ? parts[1] : string.Empty;
                            string downloadUrl = $"{XLEdgeAppState.Instance.LoginUrl?.TrimEnd('/')}/rest/secure/process/finance-report-output?processId={processId}";
                            SafeFireAndForget(() => XLEdge.Helpers.ReportGenerator.DownloadFile1Async(downloadUrl), "Handle Process+XLSX file download document title change");
                        }
                        else
                        {
                            if (IsCellInEditModeAndWarn())
                            {
                                break;
                            }

                            SafeFireAndForget(() => XLEdge.Helpers.ReportGenerator.CreateReportFromTitleAsync(title, useWaitWindow: true), "Handle document title change");
                        }
                        break;

                    case "Logs":
                        if (IsCellInEditModeAndWarn())
                        {
                            break;
                        }

                        SafeFireAndForget(() => XLEdge.Helpers.ReportGenerator.CreateLogsReportAsync(title, useWaitWindow: true), "Handle Logs document title change");
                        break;

                    case "Excel":
                        {
                            string reportId = parts.Length > 1 ? parts[1] : string.Empty;
                            string downloadUrl = $"{XLEdgeAppState.Instance.LoginUrl?.TrimEnd('/')}/web/secure/financeTemplateFileDownload?reportId={reportId}";
                            SafeFireAndForget(() => XLEdge.Helpers.ReportGenerator.DownloadFile1Async(downloadUrl), "Handle Excel file download document title change");
                            break;
                        }

                    default:
                        LogUtility.LogDebug($"WebView_DocumentTitleChanged: unrecognized command '{command}' - ignored. Title: {title}");
                        break;
                }
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, "Error in WebView_DocumentTitleChanged");
            }
        }

        // Ported from ADXExcelTaskPane1.vb's IsCellinEditMode() guard ahead of each report-generation
        // branch (WebView_DocumentTitleChanged) - matches VB.NET exactly: log a warning and stop,
        // with no user-facing message.
        private static bool IsCellInEditModeAndWarn()
        {
            if (!ExcelApplicationHelper.IsCellInEditMode())
            {
                return false;
            }

            LogUtility.LogWarn($"{nameof(WebView_DocumentTitleChanged)}: active cell is in edit mode - stopping report generation.");
            return true;
        }

        private async Task<string?> FetchWorkbookRerunIdsAsync()
        {
            const string script = @"(() => {
                let element = document.querySelector('[reruntype=xledgeworkbookrerun]');
                return element ? element.getAttribute('newrunids') : null;
                })()";

            try
            {
                await EnsureWebViewInitializedAsync();

                string? result = await RunOnUIAsync(async () =>
                {
                    if (WebCtrl?.CoreWebView2 == null)
                    {
                        return (string?)null;
                    }

                    return await WebCtrl.CoreWebView2.ExecuteScriptAsync(script);
                });

                LogUtility.LogDebug($"FetchWorkbookRerunIdsAsync result: {result}");

                if (string.IsNullOrWhiteSpace(result) || result == "null")
                {
                    return null;
                }

                // Null-forgiving: the guard above already proves result is neither null/whitespace
                // nor the literal string "null" - Roslyn's flow analysis just doesn't narrow through
                // the compound "||" condition here.
                return result!.Trim('"');
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, "Error in FetchWorkbookRerunIdsAsync");
                return null;
            }
        }

        private async Task NavigateToLoginUrlSafeAsync()
        {
            try
            {
                await EnsureWebViewInitializedAsync();

                string urlNavigate = string.Empty;

                if (appState.LoginFromGLSense)
                {
                    urlNavigate = appState.LoginUrl + "/web/public/excel-auth-redirect";
                }
                else
                {
                    bool showLogin = XLEdge.AddinModule.CurrentInstance.loginButtonVisibility();
                    string currentSource = await RunOnUIAsync(() => WebCtrl?.Source?.ToString() ?? string.Empty);

                    if (showLogin)
                    {
                        urlNavigate = appState.LoginUrl + "?excel=Y";
                    }
                    else if (!currentSource.Contains("excel=Y#Home") && !string.IsNullOrEmpty(appState.LoginToken))
                    {
                        urlNavigate = appState.LoginUrl + "/web/public/excel-auth-redirect";
                    }
                }

                if (!string.IsNullOrEmpty(urlNavigate))
                {
                    await RunOnUIAsync(() =>
                    {
                        WebCtrl.Visible = true;
                        WebCtrl.Source = new Uri(urlNavigate);
                    });
                }
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, "Error navigating to login URL");
            }
        }

        public async Task NavigateBlankAsync()
        {
            try
            {
                await RunOnUIAsync(() =>
                {
                    if (WebCtrl != null)
                    {
                        WebCtrl.Source = new Uri("about:blank");
                    }
                });
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, "Error navigating WebView to about:blank");
            }
        }

        public async Task RefreshLoginNavigationAsync()
        {
            try
            {
                await RunOnUIAsync(() =>
                {
                    if (!string.IsNullOrWhiteSpace(appState.LoginUrl))
                        SetPaneCaption(appState.LoginUrl);
                });

                await NavigateToLoginUrlSafeAsync();
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, "Failed to refresh login navigation in ADXExcelTaskPane1.RefreshLoginNavigationAsync");
            }
        }

        private void SetPaneCaption(string caption)
        {
            try
            {
                this.Text = caption;
            }
            catch (Exception ex)
            {
                LogUtility.LogWarn($"SetPaneCaption: failed to set task pane caption - {ex.Message}");
            }
        }

        public void ReleaseFocusToExcel()
        {
            try
            {
                if (this.InvokeRequired)
                {
                    this.Invoke(new Action(ReleaseFocusToExcel));
                    return;
                }

                if (WebCtrl != null && WebCtrl.CoreWebView2 != null)
                {
                    try
                    {
                        WebCtrl.CoreWebView2.ExecuteScriptAsync("document.activeElement?.blur();");
                    }
                    catch (Exception ex)
                    {
                        LogUtility.LogError($"ReleaseFocusToExcel: WebView2 blur failed - {ex.Message}");
                    }
                }

                try
                {
                    this.Focus();

                    var excelApp = ExcelApplicationHelper.GetActiveExcelApplication();
                    if (excelApp != null)
                    {
                        ExcelWindowHelper.ActivateExcelMainWindow(excelApp);
                    }
                }
                catch (Exception ex)
                {
                    LogUtility.LogDebug($"ADXExcelTaskPane1.ReleaseFocusToExcel: focus failed - {ex.Message}");
                }
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, "ADXExcelTaskPane1.ReleaseFocusToExcel failed");
            }
        }
    }
}
