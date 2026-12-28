using Ogcs = OutlookGoogleCalendarSync;
using log4net;
using System;
using System.ComponentModel;
using System.Linq;

namespace OutlookGoogleCalendarSync {
    class UserCancelledSyncException : System.Exception {
        public UserCancelledSyncException() { }
        public UserCancelledSyncException(string message) : base(message) { }
        public UserCancelledSyncException(string message, System.Exception inner) : base(message, inner) { }
    }

    public static class Exception {
        private static readonly ILog log = LogManager.GetLogger(typeof(Ogcs.Exception));

        public static void Analyse(this System.Exception ex, String warnDetail, Boolean includeStackTrace = false) {
            log.Warn(warnDetail);
            Analyse(ex, includeStackTrace: includeStackTrace);
        }
        public static void Analyse(this System.Exception ex, Boolean includeStackTrace = false) {
            if (ex is AggregateException aex) Analyse(aex);

            log4net.Core.Level logLevel = log4net.Core.Level.Error;
            if (LoggingAsFail(ex) || Outlook.Errors.LogAsFail(ex)) {
                if (ex is ApplicationException) return;
                logLevel = Program.MyFailLevel;
            }

            if (ex is Microsoft.Kiota.Abstractions.ApiException kiotaEx) {
                if (!(new System.Diagnostics.StackTrace().GetFrames()?.Any(frame => frame.GetMethod()?.Name == "GetODataError") ?? false)) { 
                    Outlook.Graph.CustomClient.Models.ODataErrors.ODataError oDataErr = Outlook.Graph.O365Errors.GetODataError(kiotaEx);
                    log.ErrorOrFail($"StatusCode: {kiotaEx.ResponseStatusCode}; Code: {oDataErr?.Error?.Code}; Message: {oDataErr?.Message}", logLevel);
                } else {
                    log.ErrorOrFail($"StatusCode: {kiotaEx.ResponseStatusCode}; Message: {kiotaEx.Message}", logLevel);
                }
                return;
            } else
                log.ErrorOrFail(ex.GetType().FullName + ": " + ex.Message, logLevel);

            String locationDetails = "<Unknown File>";
            try {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(ex, true);
                foreach (System.Diagnostics.StackFrame sf in st.GetFrames() ?? new System.Diagnostics.StackFrame[] { }) {
                    String filename = sf.GetFileName();
                    if (string.IsNullOrEmpty(filename)) continue;
                    locationDetails = $"{sf.GetMethod().Name}() at offset {sf.GetNativeOffset()} in {System.IO.Path.GetFileName(filename)}:{sf.GetFileLineNumber()}:{sf.GetFileColumnNumber()}";
                    break;
                }
            } catch (System.Exception ex2) {
                log.Error("Unable to parse exception stack. " + ex2.Message);
            }
            String errorLocation = "; Location: " + ex.TargetSite?.Name + "() in " + locationDetails;
            int errorCode = getErrorCode(ex);
            log.ErrorOrFail("Code: 0x" + errorCode.ToString("X8") + "," + errorCode.ToString() + errorLocation, logLevel);

            if (ex.InnerException != null) {
                log.ErrorOrFail("InnerException:-", logLevel);
                Analyse(ex.InnerException, false);
            }
            if (includeStackTrace) {
                try {
                    log.ErrorOrFail("Exception stack trace " + ex.StackTrace.TrimStart(), logLevel);
                    string[] envStack = Environment.StackTrace.Split(new string[] { "\r\n" }, StringSplitOptions.RemoveEmptyEntries);
                    log.ErrorOrFail("Environment stack trace " + string.Join("\r\n", envStack.Skip(3)).TrimStart(), logLevel);
                } catch (System.Exception ex2) {
                    log.Error("Unable to include stack trace. " + ex2.Message);
                }
            }
        }

        public static void Analyse(this AggregateException agex, Boolean throwError = true) {
            foreach (System.Exception ex in agex.InnerExceptions) {
                if (agex.LoggingAsFail()) ex.LogAsFail();

                if (ex is ApplicationException) {
                    if (!String.IsNullOrEmpty(ex.Message)) Forms.Main.Instance.Console.UpdateWithError(null, ex);
                    else {
                        if (ex.LoggingAsFail()) log.Fail(agex.Message);
                        else log.Error(agex.Message);
                    }

                } else if (ex is global::Google.Apis.Auth.OAuth2.Responses.TokenResponseException) {
                    AnalyseTokenResponse(ex as global::Google.Apis.Auth.OAuth2.Responses.TokenResponseException, throwError);

                } else Analyse(ex);
            }
        }

        public static String GetErrorCode(this System.Exception ex, UInt32 mask = 0xFFFFFFFF) {
            UInt32 maskedCode = (uint)(getErrorCode(ex) & mask);
            return "0x" + maskedCode.ToString("X8");
        }

        private static int getErrorCode(System.Exception ex) {
            try {
                Win32Exception w32ex = ex as Win32Exception;
                if (w32ex == null) {
                    w32ex = ex.InnerException as Win32Exception;
                }
                if (w32ex != null) {
                    return w32ex.ErrorCode;
                }
            } catch {
                log.Error("Failed to obtain Win32Exception.");
            }
            try {
                return System.Runtime.InteropServices.Marshal.GetHRForException(ex);
            } catch {
                log.Error("Failed to get HResult.");
            }
            return -1;
        }

        public static void AnalyseTokenResponse(this global::Google.Apis.Auth.OAuth2.Responses.TokenResponseException ex, Boolean throwError = true) {
            String instructions = "On the Settings > Google tab, please disconnect and re-authenticate your account.";

            log.Warn("Token response error: " + ex.Message);
            if (ex.Error.Error == "access_denied") {
                Forms.Main.Instance.Console.UpdateAndNotify("Failed to obtain Calendar access from Google - it's possible your access has been revoked.<br/>" + instructions, "google-access-revoked", Console.Markup.fail);
                LogAsFail(ref ex);

            } else if ("invalid_client;unauthorized_client".Contains(ex.Error.Error)) {
                Forms.Main.Instance.Console.UpdateAndNotify("Invalid authentication token. Account requires reauthorising.\r\n" + instructions, "google-auth-invalid", Console.Markup.fail);
                LogAsFail(ref ex);

            } else if (ex.Error.Error == "invalid_grant") {
                Forms.Main.Instance.Console.UpdateAndNotify("Google has revoked your authentication token. Account requires reauthorising.<br/>" + instructions, "google-auth-revoked", Console.Markup.fail);
                LogAsFail(ref ex);

            } else {
                log.Warn("Unknown web exception.");
                Forms.Main.Instance.Console.UpdateWithErrorAndNotify("Unable to communicate with Google. The following error occurred:", ex, "google-api-error");
            }
            if (throwError) throw ex;
        }

        /// <summary>
        /// Whether this exception (or any exception in its chain) represents a transient network
        /// connectivity problem - eg no internet, DNS failure, connection reset, timeout - as opposed
        /// to a genuine application/configuration error that a user needs to look at.
        /// </summary>
        public static Boolean IsTransientNetworkError(this System.Exception ex, Boolean logError = true) {
            if (ex.IsTaskCancellation() && (Sync.Engine.Instance.CancellationPending || Sync.Engine.CancelToken.IsCancellationRequested))
                return false; //User cancelled, not a network problem.

            if (ex is AggregateException aex && aex.InnerException != null)
                return IsTransientNetworkError(aex.InnerException, logError);

            if (ex is System.Net.Sockets.SocketException ||
                ex is System.Net.WebException ||
                ex is System.Net.Http.HttpRequestException ||
                ex is System.Threading.Tasks.TaskCanceledException
            ) {
                if (logError)
                    ex.LogAsFail().Analyse("Network connectivity problem encountered.");
                return true;
            }
            if (ex.InnerException != null)
                return IsTransientNetworkError(ex.InnerException, logError);
            return false;
        }

        /// <summary>
        /// Whether this exception (or any exception in its chain) represents a task cancellation, 
        /// as opposed to a genuine application/configuration error that a user needs to look at.
        /// </summary>
        public static Boolean IsTaskCancellation(this System.Exception ex) {
            if (ex is System.Threading.Tasks.TaskCanceledException)
                return true;
            if (ex is AggregateException aex)
                return aex.InnerExceptions.Any(IsTaskCancellation);
            return ex.InnerException != null && IsTaskCancellation(ex.InnerException);
        }

        /// <summary>
        /// Whether this exception (and all inner exceptions) represents a user cancellation of the sync operation, 
        /// as opposed to a genuine application/configuration error that a user needs to look at.
        /// </summary>
        public static Boolean IsUserCancellation(this System.Exception ex) {
            if (ex is UserCancelledSyncException)
                return true;
            Boolean cancellationRequested = Sync.Engine.Instance.CancellationPending || Sync.Engine.CancelToken.IsCancellationRequested;
            return isUserCancellation(ex, cancellationRequested);
        }

        private static Boolean isUserCancellation(System.Exception ex, Boolean cancellationRequested) {
            if (ex is UserCancelledSyncException)
                return true;
            if (ex is AggregateException aex)
                return aex.InnerExceptions.Count > 0 && aex.InnerExceptions.All(inner => isUserCancellation(inner, cancellationRequested));
            if (ex is System.OperationCanceledException)
                return cancellationRequested && (ex.InnerException == null || isUserCancellation(ex.InnerException, cancellationRequested));
            return ex.InnerException != null && isUserCancellation(ex.InnerException, cancellationRequested);
        }

        public static String FriendlyMessage(this System.Exception ex) {
            if (ex is global::Google.GoogleApiException gaex) {
                if (gaex.Error != null)
                    return gaex.Error.Message + " [" + gaex.Error.Code + "=" + gaex.HttpStatusCode + "]";
                else
                    return gaex.Message + " [" + gaex.HttpStatusCode + "]";

            } else if (ex is Microsoft.Kiota.Abstractions.ApiException gex) {
                string errCode = gex.ResponseStatusCode.ToString();
                if (gex.Data.Contains("oDataErrCode")) {
                    errCode = gex.Data["oDataErrCode"].ToString() + ", " + errCode;
                }
                return (gex.Data["oDataErrMsg"]?.ToString() ?? gex.Message).Replace("\n", "<br/>") + $" [{errCode}]";
            }
            return ex.Message + (ex.InnerException != null && !(ex.InnerException is global::Google.GoogleApiException || ex.InnerException is Microsoft.Kiota.Abstractions.ApiException) ? "<br/>" + ex.InnerException.Message : "");
        }

        #region Logging level for exception
        //FAIL is a lower level than ERROR and so will not trigger Error Reporting

        private enum LogLevel {
            ERROR,
            FAIL
        }
        private const String LogAs = "LogAs";

        /// <summary>
        /// Capture this exception as log4net FAIL (not ERROR) when logged
        /// </summary>
        public static void LogAsFail(ref System.Exception ex) {
            if (ex.Data.Contains(LogAs))
                ex.Data[LogAs] = Ogcs.Exception.LogLevel.FAIL;
            else
                ex.Data.Add(LogAs, Ogcs.Exception.LogLevel.FAIL);
        }
        /// <summary>
        /// Capture this exception as log4net FAIL (not ERROR) when logged
        /// </summary>
        public static System.Exception LogAsFail(this System.Exception ex) {
            LogAsFail(ref ex);
            if (ex is System.AggregateException agex) {
                for (int i = 0; i < agex.InnerExceptions.Count; i++) {
                    agex.InnerExceptions[i].LogAsFail();
                }
                return agex;
            }
            return ex;
        }

        /// <summary>
        /// Capture this exception as log4net FAIL (not ERROR) when logged
        /// </summary>
        public static void LogAsFail(ref System.ApplicationException ex) {
            if (ex.Data.Contains(LogAs))
                ex.Data[LogAs] = Ogcs.Exception.LogLevel.FAIL;
            else
                ex.Data.Add(LogAs, Ogcs.Exception.LogLevel.FAIL);
        }
        
        /// <summary>
        /// Capture this exception as log4net FAIL (not ERROR) when logged
        /// </summary>
        public static void LogAsFail(ref System.Runtime.InteropServices.COMException ex) {
            if (ex.Data.Contains(LogAs))
                ex.Data[LogAs] = Ogcs.Exception.LogLevel.FAIL;
            else
                ex.Data.Add(LogAs, Ogcs.Exception.LogLevel.FAIL);
        }
        
        /// <summary>
        /// Capture this exception as log4net FAIL (not ERROR) when logged
        /// </summary>
        public static void LogAsFail(ref System.NullReferenceException ex) {
            if (ex.Data.Contains(LogAs))
                ex.Data[LogAs] = Ogcs.Exception.LogLevel.FAIL;
            else
                ex.Data.Add(LogAs, Ogcs.Exception.LogLevel.FAIL);
        }

        /// <summary>Capture this exception as log4net FAIL (not ERROR) when logged</summary>
        public static void LogAsFail(ref global::Google.Apis.Auth.OAuth2.Responses.TokenResponseException ex) {
            if (ex.Data.Contains(LogAs))
                ex.Data[LogAs] = Ogcs.Exception.LogLevel.FAIL;
            else
                ex.Data.Add(LogAs, Ogcs.Exception.LogLevel.FAIL);
        }

        /// <summary>Capture this exception as log4net FAIL (not ERROR) when logged</summary>
        public static void LogAsFail(ref global::Google.GoogleApiException ex) {
            if (ex.Data.Contains(LogAs))
                ex.Data[LogAs] = Ogcs.Exception.LogLevel.FAIL;
            else
                ex.Data.Add(LogAs, Ogcs.Exception.LogLevel.FAIL);
        }

        /// <summary>Capture this exception as log4net FAIL (not ERROR) when logged</summary>
        public static void LogAsFail(ref System.Net.WebException ex) {
            if (ex.Data.Contains(LogAs))
                ex.Data[LogAs] = Ogcs.Exception.LogLevel.FAIL;
            else
                ex.Data.Add(LogAs, Ogcs.Exception.LogLevel.FAIL);
        }

        /// <summary>
        /// Check if this exception has been set to log as log4net FAIL (not ERROR)
        /// </summary>
        public static Boolean LoggingAsFail(this System.Exception ex) {
            return (ex.Data.Contains(LogAs) && ex.Data[LogAs].ToString() == LogLevel.FAIL.ToString());
        }
        #endregion
    }
}
