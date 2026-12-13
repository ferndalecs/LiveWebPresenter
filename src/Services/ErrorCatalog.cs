using System;

namespace LiveWebPresenter.Services
{
    public enum ErrorKind
    {
        Unknown,
        InvalidAddress,
        NoInternet,
        SiteUnavailable,
        DnsFailure,
        Timeout,
        Certificate,
        MissingLocalFiles,
        MissingRuntime,
        AuthenticationRequired,
        Blocked,
        BrowserFailure,
        MissingDependency,
        NotTrusted,
    }

    [Flags]
    public enum RecoveryAction
    {
        None = 0,
        Retry = 1,
        EditAddress = 2,
        OpenExternal = 4,
        ShowPreview = 8,
    }

    public sealed class ErrorInfo
    {
        public ErrorKind Kind { get; set; }
        public string Title { get; set; }
        public string Message { get; set; }
        public RecoveryAction Actions { get; set; }
    }

    /// <summary>Friendly wording and recovery options for everything that can go wrong while loading.</summary>
    public static class ErrorCatalog
    {
        public static ErrorInfo For(ErrorKind kind, string target = null)
        {
            string site = string.IsNullOrEmpty(target) ? "the website" : target;
            const RecoveryAction web = RecoveryAction.Retry | RecoveryAction.EditAddress | RecoveryAction.OpenExternal | RecoveryAction.ShowPreview;
            switch (kind)
            {
                case ErrorKind.InvalidAddress:
                    return Make(kind, "Invalid address", "The website address isn't valid. Check it for typing mistakes.", RecoveryAction.EditAddress | RecoveryAction.ShowPreview);
                case ErrorKind.NoInternet:
                    return Make(kind, "No internet connection", "This computer appears to be offline. Check the network connection, then try again.", RecoveryAction.Retry | RecoveryAction.ShowPreview);
                case ErrorKind.SiteUnavailable:
                    return Make(kind, "Website unavailable", site + " could not be reached. The site may be down, or a firewall or proxy may be blocking it.", web);
                case ErrorKind.DnsFailure:
                    return Make(kind, "Website not found", "The name " + site + " could not be found. Check the address, or the network's DNS settings.", web);
                case ErrorKind.Timeout:
                    return Make(kind, "The website is taking too long", site + " did not finish loading in time. It may be slow or busy.", web);
                case ErrorKind.Certificate:
                    return Make(kind, "Security certificate problem", site + " presented a security certificate that isn't valid, so it was not loaded to protect you. Contact the site's owner.", RecoveryAction.Retry | RecoveryAction.EditAddress | RecoveryAction.ShowPreview);
                case ErrorKind.MissingLocalFiles:
                    return Make(kind, "Local website files are missing", "The files for this local website were not found on this computer. Re-select the folder, or embed the website in the presentation before moving it.", RecoveryAction.Retry | RecoveryAction.EditAddress | RecoveryAction.ShowPreview);
                case ErrorKind.MissingRuntime:
                    return Make(kind, "Microsoft Edge WebView2 Runtime is missing", "LiveWeb Presenter needs the free Microsoft Edge WebView2 Runtime. Run the LiveWeb Presenter installer again, or install the runtime from Microsoft.", RecoveryAction.ShowPreview);
                case ErrorKind.AuthenticationRequired:
                    return Make(kind, "Sign-in required", site + " requires a sign-in method that can't be shown here. Sign in from the Insert dialog or editing view first, then try again.", web);
                case ErrorKind.Blocked:
                    return Make(kind, "Content blocked", "This content was blocked for security reasons.", RecoveryAction.EditAddress | RecoveryAction.OpenExternal | RecoveryAction.ShowPreview);
                case ErrorKind.BrowserFailure:
                    return Make(kind, "The web view stopped working", "The browser component stopped unexpectedly. PowerPoint is unaffected. Select Retry to restart it.", RecoveryAction.Retry | RecoveryAction.ShowPreview);
                case ErrorKind.MissingDependency:
                    return Make(kind, "A required component is missing", "Part of LiveWeb Presenter could not be loaded. Repair the installation from Windows Settings → Apps.", RecoveryAction.ShowPreview);
                case ErrorKind.NotTrusted:
                    return Make(kind, "Live content not loaded", "You chose not to load live content from " + site + " for this presentation.", RecoveryAction.Retry | RecoveryAction.ShowPreview);
                default:
                    return Make(kind, "The page couldn't be loaded", "Something went wrong while loading " + site + ".", web);
            }
        }

        /// <summary>Maps a WebView2 <c>CoreWebView2WebErrorStatus</c> name to an error kind.</summary>
        public static ErrorKind FromWebErrorStatus(string statusName, bool networkAvailable)
        {
            switch (statusName)
            {
                case "CertificateCommonNameIsIncorrect":
                case "CertificateExpired":
                case "ClientCertificateContainsErrors":
                case "CertificateRevoked":
                case "CertificateIsInvalid":
                    return ErrorKind.Certificate;
                case "HostNameNotResolved":
                    return networkAvailable ? ErrorKind.DnsFailure : ErrorKind.NoInternet;
                case "Disconnected":
                    return ErrorKind.NoInternet;
                case "Timeout":
                    return ErrorKind.Timeout;
                case "ServerUnreachable":
                case "CannotConnect":
                case "ConnectionAborted":
                case "ConnectionReset":
                case "ErrorHttpInvalidServerResponse":
                case "RedirectFailed":
                    return networkAvailable ? ErrorKind.SiteUnavailable : ErrorKind.NoInternet;
                case "ValidAuthenticationCredentialsRequired":
                case "ValidProxyAuthenticationRequired":
                    return ErrorKind.AuthenticationRequired;
                default:
                    return ErrorKind.Unknown;
            }
        }

        /// <summary>Navigations that end with these statuses are not errors worth showing.</summary>
        public static bool IsIgnorable(string statusName) =>
            statusName == "OperationCanceled";

        private static ErrorInfo Make(ErrorKind k, string t, string m, RecoveryAction a) =>
            new ErrorInfo { Kind = k, Title = t, Message = m, Actions = a };
    }
}
