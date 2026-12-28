using Microsoft.VisualStudio.TestTools.UnitTesting;
using System;
using Ogcs = OutlookGoogleCalendarSync;

namespace OutlookGoogleCalendarSync.Tests.SettingsStore {
    [TestClass]
    public class ProxyTests {
        [TestMethod]
        public void SanitizeProbeUri_RemovesCredentialsQueryAndFragment() {
            Uri uri = new Uri("https://user:password@example.com/path?access_token=secret#section");

            Uri sanitizedUri = Ogcs.SettingsStore.Proxy.sanitizeProbeUri(uri);

            Assert.AreEqual("https://example.com/path", sanitizedUri.AbsoluteUri);
            Assert.AreEqual(String.Empty, sanitizedUri.UserInfo);
            Assert.AreEqual(String.Empty, sanitizedUri.Query);
            Assert.AreEqual(String.Empty, sanitizedUri.Fragment);
        }
    }
}
