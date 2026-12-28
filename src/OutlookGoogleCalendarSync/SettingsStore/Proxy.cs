using Ogcs = OutlookGoogleCalendarSync;
using log4net;
using System;
using System.Net;
using System.Runtime.Serialization;

//***
//https://developers.google.com/gdata/articles/proxy_setup
//The Google API needs updating so we don't have to rely on System proxy setting
//service.RequestFactory.Proxy = new WebProxy();

namespace OutlookGoogleCalendarSync.SettingsStore {
    [DataContract(Namespace = "http://schemas.datacontract.org/2004/07/OutlookGoogleCalendarSync")]
    public class Proxy {
        private static readonly ILog log = LogManager.GetLogger(typeof(Proxy));
        private const Int32 connectionTestTimeoutMilliseconds = 5000;

        public Proxy() {
            setDefaults();
        }

        //Default values before loading from xml and attribute not yet serialized
        [OnDeserializing]
        void OnDeserializing(StreamingContext context) {
            setDefaults();
        }

        public static String DefaultBrowserAgent {
            get { return "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/138.0.0.0 Safari/537.36 Edg/138.0.0.0"; }
        }
        private void setDefaults() {
            //Default values for new class
            this.Type = "IE";
            this.Port = 8888;

            //Browser agent can cause "HTTP-403 Forbidden" if target server/URL doesn't like it.
            //"Other" can be used as a fallback
            this.BrowserUserAgent = DefaultBrowserAgent;
        }

        [DataMember]
        public string Type { get; set; }

        [DataMember]
        public string ServerName { get; set; }

        [DataMember]
        public int Port { get; set; }

        [DataMember]
        public Boolean AuthenticationRequired { get; set; }

        [DataMember]
        public string UserName { get; set; }

        [DataMember]
        public string Password { get; set; }

        [DataMember]
        public string BrowserUserAgent { get; set; }

        public static Boolean IsBrowserUserAgentValid(String userAgent) {
            return new System.Net.Http.HttpClient().DefaultRequestHeaders.UserAgent.TryParseAdd(userAgent);
        }

        public void Configure() {
            if (!IsBrowserUserAgentValid(BrowserUserAgent)) {
                log.Warn($"Browser agent '{BrowserUserAgent}' is invalid; replacing with default value.");
                BrowserUserAgent = DefaultBrowserAgent;
            }

            if (Type == "None") {
                log.Info("Removing proxy usage.");
                WebRequest.DefaultWebProxy = null;
            } else if (Type == "Custom") {
                log.Info("Setting custom proxy.");
                WebProxy wp = new WebProxy { Address = new System.Uri(string.Format("http://{0}:{1}", ServerName, Port)) };
                log.Debug("Using " + wp.Address);
                wp.BypassProxyOnLocal = true;
                if (AuthenticationRequired && !string.IsNullOrEmpty(UserName) && !string.IsNullOrEmpty(Password)) {
                    if (UserName.Contains(@"\")) {
                        try {
                            string[] usernameBits = UserName.Split('\\');
                            wp.Credentials = new NetworkCredential(usernameBits[1], Password, usernameBits[0]);
                        } catch (System.Exception ex) {
                            log.Error("Failed to extract domain from proxy username: " + UserName);
                            log.Error(ex.Message);
                        }
                    } else {
                        wp.Credentials = new NetworkCredential(UserName, Password);
                    }
                }
                WebRequest.DefaultWebProxy = wp;

            } else { //IE
                log.Info("Using default proxy (app.config / IE).");
                log.Info("Setting system-wide proxy.");
                IWebProxy iwp = WebRequest.GetSystemWebProxy();
                iwp.Credentials = CredentialCache.DefaultNetworkCredentials;
                WebRequest.DefaultWebProxy = iwp;
            }

            try {
                Uri testUri = new Uri("http://www.google.com");
                startConnectionTest(testUri, WebRequest.DefaultWebProxy, "Startup proxy connectivity test", BrowserUserAgent);
            } catch (System.Exception ex) {
                log.Info("Unable to start the startup proxy connectivity test.");
                ex.LogAsFail().Analyse();
            }
        }

        /// <summary>
        /// Starts a time-bounded, asynchronous connectivity probe for a target using the configured proxy route.
        /// </summary>
        public static void TestConnection(Uri uri, String description) {
            try {
                String userAgent = Settings.InstanceInitialiased ? Settings.Instance.Proxy.BrowserUserAgent : DefaultBrowserAgent;
                startConnectionTest(uri, WebRequest.DefaultWebProxy, description, userAgent);
            } catch (System.Exception ex) {
                log.Info($"Unable to start the {description} connectivity test.");
                ex.LogAsFail().Analyse();
            }
        }

        /// <summary>
        /// Resolves the route and runs connectivity probes on a background thread.
        /// </summary>
        private static void startConnectionTest(Uri uri, IWebProxy proxy, String description, String userAgent) {
            Uri probeUri = sanitizeProbeUri(uri);
            System.Threading.Thread connectionTestThread = new(() => {
                try {
                    Uri resolvedUri = proxy?.GetProxy(probeUri) ?? probeUri;
                    Boolean isDirect = proxy == null || proxy.IsBypassed(probeUri) || resolvedUri.Equals(probeUri);
                    String routeDescription = isDirect ? "direct" : "via proxy " + formatUriForLogging(resolvedUri);
                    log.Info($"Resolved route for {formatUriForLogging(probeUri)} ({description}): {routeDescription}.");

                    testConnection(probeUri, proxy, description + " via " + (isDirect ? "direct route" : "configured proxy route"), userAgent);
                    if (isDirect) {
                        log.Debug($"Resolved route for {formatUriForLogging(probeUri)} is direct; the target probe also covers the resolved route.");
                    } else {
                        testConnection(sanitizeProbeUri(resolvedUri), null, description + " resolved proxy endpoint direct connection", userAgent);
                    }
                } catch (System.Exception ex) {
                    log.Info($"Unable to resolve the route or complete the {description} connectivity test for {formatUriForLogging(probeUri)}.");
                    ex.LogAsFail().Analyse();
                }
            }) {
                IsBackground = true
            };
            connectionTestThread.Start();
        }

        /// <summary>
        /// Tests a URL using the specified proxy and logs the HTTP response or connection failure.
        /// </summary>
        private static void testConnection(Uri uri, IWebProxy proxy, String description, String userAgent) {
            System.Diagnostics.Stopwatch stopwatch = System.Diagnostics.Stopwatch.StartNew();
            try {
                HttpWebRequest request = (HttpWebRequest)WebRequest.Create(uri);
                request.Proxy = proxy;
                request.UserAgent = userAgent;
                request.Timeout = connectionTestTimeoutMilliseconds;
                request.ReadWriteTimeout = connectionTestTimeoutMilliseconds;

                using (HttpWebResponse response = (HttpWebResponse)request.GetResponse()) {
                    log.Info($"{description} {formatUriForLogging(uri)} responded with HTTP {(Int32)response.StatusCode} {response.StatusDescription} in {stopwatch.ElapsedMilliseconds}ms.");
                }
            } catch (WebException ex) {
                if (ex.Response is HttpWebResponse response) {
                    using (response) {
                        log.Info($"{description} {formatUriForLogging(uri)} responded with HTTP {(Int32)response.StatusCode} {response.StatusDescription} in {stopwatch.ElapsedMilliseconds}ms.");
                    }
                } else {
                    log.Info($"{description} {formatUriForLogging(uri)} returned no HTTP response after {stopwatch.ElapsedMilliseconds}ms. WebException status: {ex.Status}.{getSocketErrorCode(ex)}");
                    ex.LogAsFail().Analyse();
                }
            } catch (System.Exception ex) {
                log.Info($"{description} {formatUriForLogging(uri)} probe failed after {stopwatch.ElapsedMilliseconds}ms.{getSocketErrorCode(ex)}");
                ex.LogAsFail().Analyse();
            }
        }

        /// <summary>
        /// Returns socket error details from an exception chain, if present.
        /// </summary>
        private static String getSocketErrorCode(System.Exception ex) {
            while (ex != null) {
                if (ex is System.Net.Sockets.SocketException socketException) {
                    return $" Socket error: {socketException.SocketErrorCode} ({(Int32)socketException.SocketErrorCode}).";
                }
                ex = ex.InnerException;
            }
            return String.Empty;
        }

        /// <summary>
        /// Removes credentials and query or fragment values before a diagnostic request is sent.
        /// </summary>
        internal static Uri sanitizeProbeUri(Uri uri) {
            return new UriBuilder(uri) {
                UserName = String.Empty,
                Password = String.Empty,
                Query = String.Empty,
                Fragment = String.Empty
            }.Uri;
        }

        /// <summary>
        /// Formats a URI for logs without exposing credentials or query-string values.
        /// </summary>
        private static String formatUriForLogging(Uri uri) {
            return uri.Scheme + "://" + uri.Host + (uri.IsDefaultPort ? String.Empty : ":" + uri.Port) + uri.AbsolutePath;
        }
    }
}