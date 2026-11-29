using System;
using System.IO;
using System.Net;
using System.Net.Mail;
using System.Net.Sockets;
using System.Text;
using System.Threading.Tasks;
using DataClean.Services;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace DataClean.Tests {
    [TestClass]
    public class MailNotifierTests {
        [TestMethod]
        public void IsComplete_NeedsServerSenderAndRecipient() {
            Assert.IsTrue(new MailSettings { Host = "mail", From = "a@example.org", To = "b@example.org" }.IsComplete);
            Assert.IsFalse(new MailSettings { Host = " ", From = "a@example.org", To = "b@example.org" }.IsComplete);
            Assert.IsFalse(new MailSettings { Host = "mail", From = "a@example.org" }.IsComplete);
            Assert.IsFalse(new MailSettings { Host = "mail", To = "b@example.org" }.IsComplete);
        }

        [TestMethod]
        public async Task Send_DeliversSubjectAndRecipient_ToTheServer() {
            using (var server = new FakeSmtpServer()) {
                Task<string> conversation = server.AcceptOneAsync();
                var settings = new MailSettings { Host = "127.0.0.1", Port = server.Port, From = " absender@example.org ", To = "empfaenger@example.org" };

                MailNotifier.Send(settings, "DataClean Testmail", "Text der Nachricht");

                string received = await conversation;
                StringAssert.Contains(received, "MAIL FROM:<absender@example.org>");
                StringAssert.Contains(received, "RCPT TO:<empfaenger@example.org>");
                StringAssert.Contains(received, "DataClean Testmail");
            }
        }

        [TestMethod]
        public void Send_WithoutAReachableServer_Throws() {
            int unusedPort;
            var probe = new TcpListener(IPAddress.Loopback, 0);
            probe.Start();
            unusedPort = ((IPEndPoint)probe.LocalEndpoint).Port;
            probe.Stop();
            var settings = new MailSettings { Host = "127.0.0.1", Port = unusedPort, From = "a@example.org", To = "b@example.org" };

            Assert.ThrowsExactly<SmtpException>(() => MailNotifier.Send(settings, "Betreff", "Text"));
        }

        // Nimmt genau eine Nachricht an und liefert, was der Client gesendet hat. Nur auf 127.0.0.1.
        private sealed class FakeSmtpServer : IDisposable {
            private readonly TcpListener listener = new TcpListener(IPAddress.Loopback, 0);

            public FakeSmtpServer() {
                listener.Start();
            }

            public int Port {
                get { return ((IPEndPoint)listener.LocalEndpoint).Port; }
            }

            public async Task<string> AcceptOneAsync() {
                var received = new StringBuilder();
                using (TcpClient client = await listener.AcceptTcpClientAsync())
                using (NetworkStream stream = client.GetStream())
                using (var reader = new StreamReader(stream, Encoding.ASCII))
                using (var writer = new StreamWriter(stream, Encoding.ASCII) { NewLine = "\r\n", AutoFlush = true }) {
                    writer.WriteLine("220 localhost Testserver");
                    bool inData = false;
                    string line;
                    while ((line = await reader.ReadLineAsync()) != null) {
                        received.AppendLine(line);
                        if (inData) {
                            if (line == ".") {
                                inData = false;
                                writer.WriteLine("250 OK");
                            }
                            continue;
                        }
                        if (line.StartsWith("EHLO", StringComparison.OrdinalIgnoreCase) || line.StartsWith("HELO", StringComparison.OrdinalIgnoreCase)) {
                            writer.WriteLine("250 localhost");
                        } else if (line.StartsWith("DATA", StringComparison.OrdinalIgnoreCase)) {
                            inData = true;
                            writer.WriteLine("354 Go ahead");
                        } else if (line.StartsWith("QUIT", StringComparison.OrdinalIgnoreCase)) {
                            writer.WriteLine("221 Bye");
                            break;
                        } else {
                            writer.WriteLine("250 OK");
                        }
                    }
                }
                return received.ToString();
            }

            public void Dispose() {
                listener.Stop();
            }
        }
    }
}
