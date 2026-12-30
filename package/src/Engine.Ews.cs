// =============================================================================
//  Mailbox Transfer - engine: Exchange Server (on-premises) through Exchange Web Services
// -----------------------------------------------------------------------------
//  The source of an export or a copy, and the target of an import, can be mailboxes of an Exchange Server organisation (2016, 2019, Subscription
//  Edition) instead of Exchange Online.
//  Exchange Server has no Microsoft Graph: the same operations go through EWS, the SOAP service of the Client Access front end
//  (https://<server>/EWS/Exchange.asmx). The Graph mailbox import-export API is the EWS model brought to Graph: an item exported by
//  Graph (exportItems) is the same opaque FastTransfer stream as an item exported by EWS (ExportItems), and EWS UploadItems takes it.
//    FindFolder / GetFolder / CreateFolder     the folder tree, the folders to create
//    FindItem                                  the items of a folder (the reconciliation of an Unknown row)
//    ExportItems                               the stream of an item (the reconciliation of a PST import)
//    UploadItems (CreateAction CreateNew)      the import of one item: the stream is sent as base64, written in pieces
//  Who signs in: a Windows account (the account running the tool, Kerberos or NTLM, or the credential given). It reaches the target
//  mailbox by impersonation (the ApplicationImpersonation role, limited by a management scope) or by FullAccess on the mailbox.
//  A mailbox is named "EWS:<smtp address>" (its primary mailbox) or "EWS:<smtp address>#archive" (its In-Place archive).
//  The transport is a GraphClient used without a token: the same retries, the same shared wait after a refusal, the same counters,
//  so the jobs see an EWS target as they see a Graph one.
// =============================================================================
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Runtime.InteropServices;
using System.Security;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using System.Xml;
using System.Xml.Linq;

namespace MailboxTransfer
{
    /// <summary>How the tool reaches an Exchange Server: the EWS endpoint, the account, the way to the target mailbox.</summary>
    public sealed class EwsOptions
    {
        /// <summary>https://mail.contoso.com/EWS/Exchange.asmx</summary>
        public string Url;
        /// <summary>The account that signs in; null: the Windows account running the tool (Kerberos, else NTLM).</summary>
        public NetworkCredential Credential;
        /// <summary>True: ExchangeImpersonation (role ApplicationImpersonation). False: the account opens the mailbox with FullAccess.</summary>
        public bool Impersonate = true;
        /// <summary>The schema asked for; Exchange2013_SP1 is answered by Exchange 2016, 2019 and Subscription Edition.</summary>
        public string Version = "Exchange2013_SP1";
        /// <summary>How many times a request refused with ErrorServerBusy is sent again (after the wait the server asks for).</summary>
        public int BusyAttempts = 8;
        /// <summary>Items asked per page of a FindItem / FindFolder.</summary>
        public int PageSize = 500;
        /// <summary>The parameters of the command line that choose the account and the way to the mailbox, as the messages name them (-TargetAccess for a target, -SourceAccess for a source).</summary>
        public string AccessParameter = "-TargetAccess", CredentialParameter = "-TargetCredential";

        /// <summary>"mail.contoso.com", "https://mail.contoso.com" or the whole URL: the URL of the EWS endpoint.</summary>
        public static string NormalizeUrl(string server)
        {
            if (string.IsNullOrWhiteSpace(server)) throw new ArgumentException("The Exchange server is empty: give its name (mail.contoso.com) or the URL of EWS (https://mail.contoso.com/EWS/Exchange.asmx).");
            string s = server.Trim();
            if (!s.Contains("://")) s = "https://" + s;
            Uri u;
            if (!Uri.TryCreate(s, UriKind.Absolute, out u) || string.IsNullOrEmpty(u.Host)) throw new ArgumentException("'" + server + "' is not a server name or an URL.");
            if (u.Scheme != Uri.UriSchemeHttps) throw new ArgumentException("EWS is reached over https only: '" + server + "' is " + u.Scheme + ". The credentials of the account would cross the network in a form that can be replayed.");
            string path = u.AbsolutePath.TrimEnd('/');
            if (path.Length == 0 || path == "/") path = "/EWS/Exchange.asmx";
            else if (path.Equals("/EWS", StringComparison.OrdinalIgnoreCase)) path = "/EWS/Exchange.asmx";
            return u.Scheme + "://" + u.Authority + path;
        }
    }

    /// <summary>The ids of the mailboxes of an Exchange Server: "EWS:alex@contoso.com" (primary), "EWS:alex@contoso.com#archive" (In-Place archive).</summary>
    public static class EwsMailbox
    {
        public const string Prefix = "EWS:";
        const string ArchiveSuffix = "#archive";
        static readonly Regex Smtp = new Regex(@"^[^@\s<>""]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}$", RegexOptions.Compiled);

        public static bool IsAddress(string value) { return value != null && Smtp.IsMatch(value.Trim()); }

        public static string Id(string address, bool archive)
        {
            if (!IsAddress(address)) throw new ArgumentException("'" + address + "' is not the SMTP address of a mailbox. An Exchange Server mailbox is named by its primary SMTP address (alex@contoso.com).");
            return Prefix + address.Trim().ToLowerInvariant() + (archive ? ArchiveSuffix : "");
        }

        public static bool Is(string id) { return id != null && id.StartsWith(Prefix, StringComparison.OrdinalIgnoreCase); }

        public static bool IsArchive(string id) { return Is(id) && id.EndsWith(ArchiveSuffix, StringComparison.OrdinalIgnoreCase); }

        public static string Address(string id)
        {
            if (!Is(id)) throw new ArgumentException("'" + id + "' is not the id of an Exchange Server mailbox (EWS:<address>).");
            string rest = id.Substring(Prefix.Length);
            return IsArchive(id) ? rest.Substring(0, rest.Length - ArchiveSuffix.Length) : rest;
        }

        /// <summary>The distinguished folder at the top of the folders a user sees.</summary>
        public static string RootName(string id) { return IsArchive(id) ? "archivemsgfolderroot" : "msgfolderroot"; }

        /// <summary>The distinguished folder of Recoverable Items (what was deleted from Deleted Items, purged, held, versions).</summary>
        public static string RecoverableRootName(string id) { return IsArchive(id) ? "archiverecoverableitemsroot" : "recoverableitemsroot"; }
    }

    /// <summary>
    /// The account a process without a credential signs in with. A process started by runas /netonly (a NewCredentials logon session) keeps the local identity of its
    /// starter and reaches the network with the account given to runas, which Windows does not tell: the messages must not name the local account as the one Exchange sees.
    /// Any failure of the check means "not a NewCredentials session".
    /// </summary>
    public static class WindowsLogon
    {
        const uint TokenQuery = 0x0008;
        const int TokenStatistics = 10;
        const uint NewCredentials = 9;

        [StructLayout(LayoutKind.Sequential)] struct Luid { public uint LowPart; public int HighPart; }
        [StructLayout(LayoutKind.Sequential)] struct LsaString { public ushort Length, MaximumLength; public IntPtr Buffer; }
        [StructLayout(LayoutKind.Sequential)]
        struct LogonSessionData { public uint Size; public Luid LogonId; public LsaString UserName, LogonDomain, AuthenticationPackage; public uint LogonType; }

        [DllImport("advapi32.dll", SetLastError = true)] static extern bool OpenProcessToken(IntPtr process, uint access, out IntPtr token);
        [DllImport("advapi32.dll", SetLastError = true)] static extern bool GetTokenInformation(IntPtr token, int infoClass, byte[] info, int length, out int returned);
        [DllImport("secur32.dll")] static extern int LsaGetLogonSessionData(ref Luid logonId, out IntPtr data);
        [DllImport("secur32.dll")] static extern int LsaFreeReturnBuffer(IntPtr buffer);
        [DllImport("kernel32.dll")] static extern IntPtr GetCurrentProcess();
        [DllImport("kernel32.dll")] static extern bool CloseHandle(IntPtr handle);

        static readonly Lazy<bool> Detected = new Lazy<bool>(Detect);

        /// <summary>True when this process runs in a NewCredentials logon session (runas /netonly).</summary>
        public static bool IsNetworkOnly { get { return Detected.Value; } }

        static bool Detect()
        {
            IntPtr token = IntPtr.Zero, data = IntPtr.Zero;
            try
            {
                if (!OperatingSystem.IsWindows() || !OpenProcessToken(GetCurrentProcess(), TokenQuery, out token)) return false;
                var statistics = new byte[256];
                int returned;
                if (!GetTokenInformation(token, TokenStatistics, statistics, statistics.Length, out returned)) return false;
                // TOKEN_STATISTICS: TokenId (LUID), then AuthenticationId (LUID)
                var logon = new Luid { LowPart = BitConverter.ToUInt32(statistics, 8), HighPart = BitConverter.ToInt32(statistics, 12) };
                if (LsaGetLogonSessionData(ref logon, out data) != 0 || data == IntPtr.Zero) return false;
                return Marshal.PtrToStructure<LogonSessionData>(data).LogonType == NewCredentials;
            }
            catch { return false; }
            finally
            {
                if (data != IntPtr.Zero) { try { LsaFreeReturnBuffer(data); } catch { } }
                if (token != IntPtr.Zero) CloseHandle(token);
            }
        }

        /// <summary>The account of the process for a message: with the local name in full, or short for a line that already says what it is about.</summary>
        public static string RunningAccount(bool full)
        {
            string local = Environment.UserDomainName + "\\" + Environment.UserName;
            if (IsNetworkOnly) return "the network account of this process (runas /netonly" + (full ? "; local session " + local : "") + ")";
            return full ? "the Windows account running the tool (" + local + ")" : "the account running the tool";
        }
    }

    /// <summary>
    /// Decodes the base64 text of an XML element given in pieces of any size and writes the bytes to a stream (and a hash). Spaces and line breaks are ignored; the 0 to 3 characters
    /// that do not complete a group of 4 wait for the next piece; the padding ends the data. Text that is not base64, or that stops inside a group, is a FormatException.
    /// </summary>
    public sealed class Base64TextWriter
    {
        /// <summary>Characters read from the XML reader at a time.</summary>
        public const int ChunkChars = 32 * 1024;
        static readonly char[] Blanks = { ' ', '\t', '\r', '\n' };
        readonly Stream _dest;
        readonly IncrementalHash _hash;
        readonly char[] _pending = new char[4];
        int _pendingLength;
        bool _ended;
        char[] _clean = new char[0];
        byte[] _bytes = new byte[ChunkChars / 4 * 3 + 3];
        public long Bytes { get; private set; }

        public Base64TextWriter(Stream dest, IncrementalHash hash = null) { _dest = dest; _hash = hash; }

        public void Write(char[] chars, int offset, int count) { Write(new ReadOnlySpan<char>(chars, offset, count)); }

        public void Write(ReadOnlySpan<char> text)
        {
            if (text.Length == 0) return;
            if (text.IndexOfAny(Blanks) < 0) { Group(text); return; }
            if (_clean.Length < text.Length) _clean = new char[text.Length];
            int n = 0;
            while (!text.IsEmpty)
            {
                int blank = text.IndexOfAny(Blanks);
                ReadOnlySpan<char> run = blank < 0 ? text : text.Slice(0, blank);
                run.CopyTo(new Span<char>(_clean, n, run.Length));
                n += run.Length;
                text = blank < 0 ? ReadOnlySpan<char>.Empty : text.Slice(blank + 1);
            }
            Group(new ReadOnlySpan<char>(_clean, 0, n));
        }

        /// <summary>Text without blanks: completes the pending group, decodes the whole groups, keeps the rest.</summary>
        void Group(ReadOnlySpan<char> text)
        {
            if (text.Length == 0) return;
            if (_ended) throw new FormatException("there is data after the padding");
            if (_pendingLength > 0)
            {
                int take = Math.Min(4 - _pendingLength, text.Length);
                text.Slice(0, take).CopyTo(new Span<char>(_pending, _pendingLength, take));
                _pendingLength += take;
                text = text.Slice(take);
                if (_pendingLength < 4) return;
                Decode(new ReadOnlySpan<char>(_pending, 0, 4));
                _pendingLength = 0;
                if (text.Length > 0 && _ended) throw new FormatException("there is data after the padding");
            }
            int whole = text.Length / 4 * 4;
            if (whole > 0) Decode(text.Slice(0, whole));
            if (whole < text.Length)
            {
                if (_ended) throw new FormatException("there is data after the padding");
                text.Slice(whole).CopyTo(new Span<char>(_pending, 0, text.Length - whole));
                _pendingLength = text.Length - whole;
            }
        }

        void Decode(ReadOnlySpan<char> groups)
        {
            int need = groups.Length / 4 * 3;
            if (_bytes.Length < need) _bytes = new byte[need];
            int padding = groups.IndexOf('=');
            if (padding >= 0 && padding < groups.Length - 2) throw new FormatException("there is data after the padding");
            int written;
            if (!Convert.TryFromBase64Chars(groups, _bytes, out written)) throw new FormatException("it is not base64");
            if (groups[groups.Length - 1] == '=') _ended = true;
            _dest.Write(_bytes, 0, written);
            if (_hash != null) _hash.AppendData(_bytes, 0, written);
            Bytes += written;
        }

        /// <summary>The data is complete: no group is left half read.</summary>
        public void Finish()
        {
            if (_pendingLength != 0) throw new FormatException("it stops in the middle of a group of 4 characters");
        }

        /// <summary>
        /// Reads the content of the element the reader is on (not empty) into <paramref name="writer"/>, in pieces of <paramref name="chunk"/>, and leaves the reader after its end tag.
        /// An element inside it, or anything that is not base64, is a FormatException.
        /// </summary>
        public static void ReadElement(XmlReader r, Base64TextWriter writer, char[] chunk)
        {
            int depth = r.Depth;
            r.Read();
            while (!(r.NodeType == XmlNodeType.EndElement && r.Depth == depth))
            {
                switch (r.NodeType)
                {
                    case XmlNodeType.Text: case XmlNodeType.CDATA: case XmlNodeType.Whitespace: case XmlNodeType.SignificantWhitespace:
                        int n;
                        while ((n = r.ReadValueChunk(chunk, 0, chunk.Length)) > 0) writer.Write(chunk, 0, n);
                        break;
                    case XmlNodeType.Element:
                        throw new FormatException("it holds the element " + r.LocalName);
                    default:
                        if (r.EOF) throw new XmlException("The answer ends in the middle of the data.");
                        break;
                }
                r.Read();
            }
            writer.Finish();
            r.Read();
        }

        /// <summary>Leaves the reader after the end tag of the element of depth <paramref name="depth"/> it is in.</summary>
        public static void SkipElement(XmlReader r, int depth)
        {
            while (!r.EOF && !(r.NodeType == XmlNodeType.EndElement && r.Depth == depth)) r.Read();
            r.Read();
        }
    }

    /// <summary>
    /// The HTTP transport of an EwsClient: the requests go through the handler that signs in with Negotiate (Kerberos, else NTLM) or, once the client has fallen back, through the one
    /// that offers NTLM only. A handler given by the caller (a test) is used for both; each request then says which one was meant in its options (<see cref="NtlmOption"/>).
    /// </summary>
    sealed class EwsHandler : HttpMessageHandler
    {
        public static readonly HttpRequestOptionsKey<bool> NtlmOption = new HttpRequestOptionsKey<bool>("MailboxTransfer.EwsNtlm");
        readonly HttpMessageInvoker _negotiate, _ntlm;
        /// <summary>True: the requests sign in with NTLM only.</summary>
        public volatile bool Ntlm;

        public EwsHandler(HttpMessageHandler given, EwsOptions options)
        {
            if (given != null) _negotiate = _ntlm = new HttpMessageInvoker(given);
            else { _negotiate = new HttpMessageInvoker(EwsClient.CreateHandler(options, false)); _ntlm = new HttpMessageInvoker(EwsClient.CreateHandler(options, true)); }
        }

        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken ct)
        {
            bool ntlm = Ntlm;
            request.Options.Set(NtlmOption, ntlm);
            return (ntlm ? _ntlm : _negotiate).SendAsync(request, ct);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing) { _negotiate.Dispose(); _ntlm.Dispose(); }
            base.Dispose(disposing);
        }
    }

    /// <summary>The calls of EWS the tool makes. Every error comes out as a GraphException, with a status that says what the jobs must do.</summary>
    public sealed class EwsClient : IDisposable
    {
        public const string SoapNs = "http://schemas.xmlsoap.org/soap/envelope/";
        public const string TypesNs = "http://schemas.microsoft.com/exchange/services/2006/types";
        public const string MessagesNs = "http://schemas.microsoft.com/exchange/services/2006/messages";
        static readonly XNamespace T = TypesNs, M = MessagesNs;

        /// <summary>The well-known folders the plans match by name (the same names as wellKnownName of Graph).</summary>
        public static readonly string[] WellKnownNames = { "inbox", "sentitems", "deleteditems", "drafts", "outbox", "junkemail", "calendar", "contacts", "tasks", "notes", "journal" };

        public EwsOptions Options { get; }
        /// <summary>Retries, the shared wait after a refusal, the counters and the observers of the jobs.</summary>
        public GraphClient Transport { get; }
        /// <summary>Who signs in, for the messages ("CONTOSO\svc-mbt", "the Windows account running the tool" or, under runas /netonly, "the network account of this process").</summary>
        public string AccountText { get; }

        readonly EwsHandler _route;
        /// <summary>A request of this client got a 2xx answer: the account and the way to the server are right.</summary>
        volatile bool _signedIn;
        int _ntlmWarned;
        string _ntlmWarning;
        readonly object _authLock = new object();
        static readonly Random Jitter = new Random();

        /// <summary>
        /// Set once the server refused the Negotiate sign-in (Kerberos) of the first request and NTLM was accepted: what to tell the operator. Null while Negotiate works.
        /// </summary>
        public string NtlmFallbackWarning { get { return _ntlmWarning; } }

        int _warningTaken;
        /// <summary>The warning of <see cref="NtlmFallbackWarning"/> the first time it is asked for after the fallback, then null: the caller that prints it prints it once.</summary>
        public string TakeNtlmFallbackWarning()
        {
            string warning = _ntlmWarning;
            return warning != null && Interlocked.Exchange(ref _warningTaken, 1) == 0 ? warning : null;
        }

        public EwsClient(EwsOptions options, GraphOptions graphOptions = null, HttpMessageHandler handler = null)
        {
            if (options == null) throw new ArgumentNullException("options");
            Options = options;
            Options.Url = EwsOptions.NormalizeUrl(options.Url);
            AccountText = options.Credential == null ? WindowsLogon.RunningAccount(true)
                : (string.IsNullOrEmpty(options.Credential.Domain) ? options.Credential.UserName : options.Credential.Domain + "\\" + options.Credential.UserName);
            _route = new EwsHandler(handler, options);
            Transport = new GraphClient(() => null, graphOptions, _route);
            Transport.UseCasErrorCode = true;
        }

        /// <summary>
        /// The HTTP handler that signs in to an Exchange Server. The answers are not compressed: the link to an Exchange Server is a LAN, and decompressing would only cost CPU.
        /// <paramref name="ntlmOnly"/>: only NTLM is offered to the server, with the given account or the one the process runs as.
        /// </summary>
        public static SocketsHttpHandler CreateHandler(EwsOptions options, bool ntlmOnly)
        {
            ICredentials credentials = options.Credential ?? CredentialCache.DefaultCredentials;
            if (ntlmOnly)
            {
                var cache = new CredentialCache();
                cache.Add(new Uri(new Uri(options.Url).GetLeftPart(UriPartial.Authority)), "NTLM", options.Credential ?? CredentialCache.DefaultNetworkCredentials);
                credentials = cache;
            }
            return new SocketsHttpHandler
            {
                AllowAutoRedirect = false,
                AutomaticDecompression = DecompressionMethods.None,
                PooledConnectionLifetime = TimeSpan.FromMinutes(10),
                Credentials = credentials,
                PreAuthenticate = true
            };
        }

        public void Dispose() { Transport.Dispose(); }

        // ---------------------------------------------------------------------------------------------
        //  Envelope, sending, errors
        // ---------------------------------------------------------------------------------------------

        static string X(string s) { return SecurityElement.Escape(s ?? ""); }

        string Head(string mailboxId)
        {
            var sb = new StringBuilder(600);
            sb.Append("<?xml version=\"1.0\" encoding=\"utf-8\"?>")
              .Append("<soap:Envelope xmlns:soap=\"").Append(SoapNs).Append("\" xmlns:t=\"").Append(TypesNs).Append("\" xmlns:m=\"").Append(MessagesNs).Append("\">")
              .Append("<soap:Header><t:RequestServerVersion Version=\"").Append(X(Options.Version)).Append("\"/>");
            if (Options.Impersonate && mailboxId != null)
                sb.Append("<t:ExchangeImpersonation><t:ConnectingSID><t:SmtpAddress>").Append(X(EwsMailbox.Address(mailboxId))).Append("</t:SmtpAddress></t:ConnectingSID></t:ExchangeImpersonation>");
            sb.Append("</soap:Header><soap:Body>");
            return sb.ToString();
        }

        const string Tail = "</soap:Body></soap:Envelope>";

        /// <summary>A distinguished folder of the mailbox (with the mailbox named when the account opens it by FullAccess).</summary>
        string Distinguished(string name, string mailboxId)
        {
            if (Options.Impersonate) return "<t:DistinguishedFolderId Id=\"" + name + "\"/>";
            return "<t:DistinguishedFolderId Id=\"" + name + "\"><t:Mailbox><t:EmailAddress>" + X(EwsMailbox.Address(mailboxId)) + "</t:EmailAddress></t:Mailbox></t:DistinguishedFolderId>";
        }

        string FolderRef(string mailboxId, string folderId)
        {
            if (string.IsNullOrEmpty(folderId)) return Distinguished(EwsMailbox.RootName(mailboxId), mailboxId);
            // the well-known name of Recoverable Items is a distinguished folder here, the one of the archive for the archive
            if (string.Equals(folderId, RecoverableItems.RootWellKnown, StringComparison.OrdinalIgnoreCase)) return Distinguished(EwsMailbox.RecoverableRootName(mailboxId), mailboxId);
            return "<t:FolderId Id=\"" + X(folderId) + "\"/>";
        }

        Dictionary<string, string> Headers(string mailboxId)
        {
            // the front end sends the request to the server of the mailbox (and keeps it there)
            return mailboxId == null ? null : new Dictionary<string, string> { { "X-AnchorMailbox", EwsMailbox.Address(mailboxId) } };
        }

        /// <summary>Sends one request (a body built again for every attempt) and gives the answer. ErrorServerBusy is waited for and sent again.</summary>
        HttpResponseMessage Send(string mailboxId, Func<HttpContent> body, bool idempotent, CancellationToken ct, HttpCompletionOption completion = HttpCompletionOption.ResponseContentRead)
        {
            int signIns = 0, refusals = 0;
            for (int busy = 1; ; busy++)
            {
                bool ntlmSent = _route.Ntlm;
                try
                {
                    HttpResponseMessage resp = Transport.Send("POST", Options.Url, body, authorize: false, idempotent: idempotent, completion: completion, ct: ct, headers: Headers(mailboxId));
                    SignedIn(ntlmSent);
                    return resp;
                }
                catch (GraphException ex) when (ex.StatusCode == 401)
                {
                    // A 401 is answered before the request is processed: nothing was done, so it is sent again.
                    if (!RetrySignIn(ex, ntlmSent, ref signIns, ref refusals, ct)) throw Translate(ex, mailboxId);
                    busy--;
                }
                catch (GraphException ex) when (ex.ErrorCode == "ErrorServerBusy" && busy < Options.BusyAttempts)
                {
                    // the request was refused: nothing was done, so even an UploadItems is sent again
                    double seconds = BackOffSeconds(ex.Message) ?? Math.Min(60, 2 * Math.Pow(2, busy - 1));
                    Transport.ReportThrottle(503, seconds, "POST", Options.Url, ct);
                }
                catch (GraphException ex) { throw Translate(ex, mailboxId); }
            }
        }

        /// <summary>How many times a request refused with 401 after a success is sent again (waits of about 0.5, 1, 2 then 4 seconds).</summary>
        const int SignInRetries = 4;

        /// <summary>
        /// Whether a request refused with 401 is sent again. Before any success a wrong account must fail fast: one more try, and when the server offers both Negotiate and NTLM and
        /// Negotiate was refused (Kerberos that the server cannot validate), the retry signs in with NTLM only. After a success the account is right: a refusal comes from a handshake that
        /// went wrong now and then (a load balancer, a domain controller that limits the NTLM pass-through of many new connections), so it is asked again a few times, a little later each time.
        /// </summary>
        bool RetrySignIn(GraphException ex, bool ntlmSent, ref int signIns, ref int refusals, CancellationToken ct)
        {
            if (_signedIn)
            {
                if (refusals >= SignInRetries) return false;
                double seconds = 0.5 * Math.Pow(2, refusals++);
                lock (Jitter) { seconds *= 0.75 + Jitter.NextDouble() * 0.5; }
                Transport.WaitBeforeRetry(seconds, ct);
                return true;
            }
            lock (_authLock)
            {
                if (!ntlmSent && _route.Ntlm) return true;
                if (!ntlmSent && OffersNegotiateAndNtlm(ex)) { _route.Ntlm = true; signIns = 1; return true; }
            }
            return ++signIns < 2;
        }

        static bool OffersNegotiateAndNtlm(GraphException ex)
        {
            bool negotiate = false, ntlm = false;
            foreach (string scheme in ex.AuthenticateSchemes)
            {
                if (string.Equals(scheme, "Negotiate", StringComparison.OrdinalIgnoreCase)) negotiate = true;
                else if (string.Equals(scheme, "NTLM", StringComparison.OrdinalIgnoreCase)) ntlm = true;
            }
            return negotiate && ntlm;
        }

        void SignedIn(bool ntlmSent)
        {
            _signedIn = true;
            if (!ntlmSent || Interlocked.Exchange(ref _ntlmWarned, 1) != 0) return;
            _ntlmWarning = "Exchange Server " + new Uri(Options.Url).Host + ": Kerberos sign-in refused, Windows authentication continues with NTLM. Check the Kerberos setup of the name (alternate service account of the load-balanced name).";
            Action<string> notice = Transport.Notice;
            if (notice != null) { try { notice(_ntlmWarning); } catch (Exception) { } }
        }

        XDocument Call(string mailboxId, string operation, bool idempotent, CancellationToken ct)
        {
            string envelope = Head(mailboxId) + operation + Tail;
            using (HttpResponseMessage resp = Send(mailboxId, () => new StringContent(envelope, Encoding.UTF8, "text/xml"), idempotent, ct))
            using (Stream s = resp.Content.ReadAsStreamAsync().GetAwaiter().GetResult())
            {
                try { return XDocument.Load(s); }
                catch (XmlException ex) { throw new GraphException(0, "EwsAnswerUnreadable", "Exchange answered, but its answer is not readable XML (" + ex.Message + ").", Options.Url); }
            }
        }

        static readonly Regex BackOff = new Regex(@"BackOffMilliseconds=(?<ms>\d+)", RegexOptions.Compiled);
        static double? BackOffSeconds(string message)
        {
            Match m = message == null ? Match.Empty : BackOff.Match(message);
            return m.Success ? Math.Min(600, double.Parse(m.Groups["ms"].Value, CultureInfo.InvariantCulture) / 1000.0) : (double?)null;
        }

        /// <summary>The status the jobs act on for a response code of EWS: 4xx and 503 mean nothing was created, 401 / 403 stop the job, 500 may have created the item.</summary>
        public static int StatusFor(string code)
        {
            switch (code ?? "")
            {
                case "ErrorItemNotFound": case "ErrorFolderNotFound": case "ErrorParentFolderNotFound": case "ErrorNonExistentMailbox": case "ErrorMailboxNotFound":
                case "ErrorInvalidSmtpAddress": case "ErrorNoPublicFolderReplicaAvailable":
                    return 404;
                case "ErrorAccessDenied": case "ErrorImpersonateUserDenied": case "ErrorImpersonationDenied": case "ErrorImpersonationFailed": case "ErrorQuotaExceeded":
                case "ErrorSendAsDenied": case "ErrorDelegateNoUser": case "ErrorNotDelegate": case "ErrorAccountDisabled": case "ErrorMailboxLogonFailed":
                    return 403;
                case "ErrorFolderExists": case "ErrorDuplicateInputFolderNames":
                    return 409;
                case "ErrorMessageSizeExceeded":
                    return 413;
                case "ErrorServerBusy": case "ErrorMailboxStoreUnavailable": case "ErrorMailboxMoveInProgress": case "ErrorInternalServerTransientError": case "ErrorConnectionFailed":
                    return 503;
                case "ErrorInternalServerError": case "ErrorTimeoutExpired": case "ErrorBatchProcessingStopped": case "":
                    return 500;
                default:
                    // any other code is a refusal of the request (schema, data, property): nothing was created
                    return code.StartsWith("Error", StringComparison.Ordinal) ? 400 : 500;
            }
        }

        /// <summary>The front end did not reach a mailbox server: nothing was done.</summary>
        internal static bool ServerNotReached(string code) { return code == "ServerLocatorError" || code == "MailboxDatabaseOffline" || code == "DatabaseNotFound"; }

        /// <summary>An error of the transport, in the words of an Exchange administrator.</summary>
        GraphException Translate(GraphException ex, string mailboxId)
        {
            string who = mailboxId == null ? "" : " (mailbox " + EwsMailbox.Address(mailboxId) + ")";
            if (ex.StatusCode == 401)
                return new GraphException(401, "EwsUnauthorized", "Exchange refused the sign-in of " + AccountText + " at " + Options.Url + who + ": the account, its password or the authentication of the EWS virtual directory (Windows authentication, Negotiate or NTLM) is not right (" + Options.CredentialParameter + " gives another account). " + ex.Message, ex.Url);
            if (ServerNotReached(ex.ErrorCode))
                return new GraphException(503, ex.ErrorCode, "Exchange cannot reach the server of " + (mailboxId == null ? "the mailbox" : EwsMailbox.Address(mailboxId)) + " (" + ex.ErrorCode + "): its mailbox database is not mounted, the server is down, or the address is not a mailbox of this organisation. Check Get-MailboxDatabase -Status and the address, then run again. " + ex.Message, ex.Url);
            if (ex.StatusCode == 500 && !string.IsNullOrEmpty(ex.ErrorCode) && ex.ErrorCode.StartsWith("Error", StringComparison.Ordinal))
            {
                int status = StatusFor(ex.ErrorCode);
                return new GraphException(status, ex.ErrorCode, Explain(ex.ErrorCode, ex.Message, mailboxId), ex.Url);
            }
            if (ex.StatusCode == 0 && ex.ErrorCode == "NetworkError" && ex.Message.IndexOf("SSL", StringComparison.OrdinalIgnoreCase) >= 0)
                return new GraphException(0, "NetworkError", ex.Message + " The certificate of " + Options.Url + " must be trusted by this computer (its issuer in the trusted roots, the name of the URL in the certificate).", ex.Url);
            return ex;
        }

        string Explain(string code, string message, string mailboxId)
        {
            string box = mailboxId == null ? "the mailbox" : EwsMailbox.Address(mailboxId);
            switch (code)
            {
                case "ErrorImpersonateUserDenied": case "ErrorImpersonationDenied": case "ErrorImpersonationFailed":
                    return AccountText + " may not impersonate " + box + ": give it the ApplicationImpersonation role with a management scope that holds this mailbox (New-ManagementRoleAssignment -Role ApplicationImpersonation -User <account> -CustomRecipientWriteScope <scope>), or use " + Options.AccessParameter + " FullAccess with FullAccess on the mailbox. " + message;
                case "ErrorNonExistentMailbox": case "ErrorMailboxNotFound": case "ErrorInvalidSmtpAddress":
                    return "Exchange has no mailbox " + box + ": give its primary SMTP address (Get-Mailbox <name> | Select PrimarySmtpAddress). " + message;
                case "ErrorAccessDenied": case "ErrorMailboxLogonFailed":
                    return AccountText + " cannot open " + box + (Options.Impersonate ? "" : ": with " + Options.AccessParameter + " FullAccess it needs FullAccess on the mailbox (Add-MailboxPermission <mailbox> -User <account> -AccessRights FullAccess)") + ". " + message;
                case "ErrorFolderNotFound":
                    return mailboxId != null && EwsMailbox.IsArchive(mailboxId)
                        ? "The archive of " + box + " cannot be found: the mailbox may have no archive (Get-Mailbox <name> | Select ArchiveStatus, ArchiveDatabase; Enable-Mailbox <name> -Archive; an archive enabled in the last hours can stay unseen by EWS until its application pool, MSExchangeServicesAppPool, is recycled), or the folder was removed. " + message
                        : message;
                case "ErrorQuotaExceeded":
                    return "The mailbox " + box + " is full (its quota is reached): nothing more can be created in it until its quota is raised or room is made. " + message;
                default:
                    return message;
            }
        }

        /// <summary>The response messages of an answer (the elements that carry ResponseClass).</summary>
        static List<XElement> Messages(XDocument doc)
        {
            return doc.Descendants().Where(e => e.Attribute("ResponseClass") != null && e.Name.Namespace == M).ToList();
        }

        /// <summary>A response message that is an error, as the exception the jobs understand.</summary>
        GraphException Failure(XElement msg, string operation, string mailboxId)
        {
            string code = (string)msg.Element(M + "ResponseCode") ?? "";
            string text = (string)msg.Element(M + "MessageText") ?? code;
            return new GraphException(StatusFor(code), code, operation + " -> " + code + ": " + Explain(code, text, mailboxId), Options.Url);
        }

        XElement Single(XDocument doc, string operation, string mailboxId)
        {
            XElement msg = Messages(doc).FirstOrDefault();
            if (msg == null) throw new GraphException(0, "EwsAnswerUnreadable", operation + ": Exchange answered without a response message.", Options.Url);
            if ((string)msg.Attribute("ResponseClass") == "Error") throw Failure(msg, operation, mailboxId);
            return msg;
        }

        // ---------------------------------------------------------------------------------------------
        //  Folders
        // ---------------------------------------------------------------------------------------------

        const string FolderShape = "<m:FolderShape><t:BaseShape>IdOnly</t:BaseShape><t:AdditionalProperties>"
            + "<t:FieldURI FieldURI=\"folder:DisplayName\"/><t:FieldURI FieldURI=\"folder:ParentFolderId\"/><t:FieldURI FieldURI=\"folder:FolderClass\"/>"
            + "<t:FieldURI FieldURI=\"folder:ChildFolderCount\"/><t:FieldURI FieldURI=\"folder:TotalCount\"/>"
            + "<t:ExtendedFieldURI PropertyTag=\"0x0E08\" PropertyType=\"Long\"/></t:AdditionalProperties></m:FolderShape>";

        /// <summary>PR_MESSAGE_SIZE_EXTENDED of a folder: the size of the messages it holds, in bytes (-1 when the answer has none).</summary>
        static long FolderSize(XElement f)
        {
            foreach (XElement p in f.Elements(T + "ExtendedProperty"))
            {
                XElement uri = p.Element(T + "ExtendedFieldURI");
                string tag = uri == null ? null : (string)uri.Attribute("PropertyTag");
                int n;
                if (tag == null || !tag.StartsWith("0x", StringComparison.OrdinalIgnoreCase) || !int.TryParse(tag.Substring(2), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out n) || n != 0x0E08) continue;
                long size;
                if (long.TryParse((string)p.Element(T + "Value"), NumberStyles.Integer, CultureInfo.InvariantCulture, out size) && size >= 0) return size;
            }
            return -1;
        }

        static FolderInfo ParseFolder(XElement f)
        {
            XElement id = f.Element(T + "FolderId"), parent = f.Element(T + "ParentFolderId");
            string cls = (string)f.Element(T + "FolderClass");
            if (string.IsNullOrEmpty(cls))
                cls = f.Name.LocalName == "CalendarFolder" ? "IPF.Appointment" : f.Name.LocalName == "ContactsFolder" ? "IPF.Contact" : f.Name.LocalName == "TasksFolder" ? "IPF.Task" : "IPF.Note";
            int children, total;
            int.TryParse((string)f.Element(T + "ChildFolderCount"), NumberStyles.Integer, CultureInfo.InvariantCulture, out children);
            int.TryParse((string)f.Element(T + "TotalCount"), NumberStyles.Integer, CultureInfo.InvariantCulture, out total);
            return new FolderInfo
            {
                Id = id == null ? null : (string)id.Attribute("Id"),
                ParentFolderId = parent == null ? null : (string)parent.Attribute("Id"),
                DisplayName = (string)f.Element(T + "DisplayName"),
                Type = cls, ChildFolderCount = children, TotalItemCount = total, TotalSize = FolderSize(f)
            };
        }

        /// <summary>The folders below one folder (null: the top of the mailbox), one level (Shallow) or all of them (Deep), every page. Search folders are left out: nothing is imported into them.</summary>
        public List<FolderInfo> FindFolders(string mailboxId, string parentFolderId, bool deep, CancellationToken ct)
        {
            var list = new List<FolderInfo>();
            for (int offset = 0; ; )
            {
                ct.ThrowIfCancellationRequested();
                string op = "<m:FindFolder Traversal=\"" + (deep ? "Deep" : "Shallow") + "\">" + FolderShape
                    + "<m:IndexedPageFolderView MaxEntriesReturned=\"" + Options.PageSize + "\" Offset=\"" + offset + "\" BasePoint=\"Beginning\"/>"
                    + "<m:ParentFolderIds>" + FolderRef(mailboxId, parentFolderId) + "</m:ParentFolderIds></m:FindFolder>";
                XElement msg = Single(Call(mailboxId, op, true, ct), "FindFolder", mailboxId);
                XElement root = msg.Element(M + "RootFolder");
                if (root == null) break;
                XElement folders = root.Element(T + "Folders");
                int got = 0;
                if (folders != null)
                    foreach (XElement f in folders.Elements())
                    {
                        got++;
                        if (f.Name.LocalName == "SearchFolder") continue;
                        list.Add(ParseFolder(f));
                    }
                bool last = string.Equals((string)root.Attribute("IncludesLastItemInRange"), "true", StringComparison.OrdinalIgnoreCase);
                int next;
                if (last || got == 0) break;
                offset = int.TryParse((string)root.Attribute("IndexedPagingOffset"), NumberStyles.Integer, CultureInfo.InvariantCulture, out next) && next > offset ? next : offset + got;
            }
            return list;
        }

        /// <summary>Folders asked by their id or by a distinguished name ("inbox"), at once. A folder that cannot be read is null in the answer (in the order asked).</summary>
        List<FolderInfo> GetFolders(string mailboxId, IList<string> refs, CancellationToken ct)
        {
            string op = "<m:GetFolder>" + FolderShape + "<m:FolderIds>" + string.Concat(refs) + "</m:FolderIds></m:GetFolder>";
            XDocument doc = Call(mailboxId, op, true, ct);
            var result = new List<FolderInfo>();
            foreach (XElement msg in Messages(doc))
            {
                XElement f = (string)msg.Attribute("ResponseClass") == "Error" ? null : msg.Element(M + "Folders")?.Elements().FirstOrDefault();
                result.Add(f == null ? null : ParseFolder(f));
            }
            return result;
        }

        /// <summary>One folder by its id (null: the top of the mailbox); GraphException 404 when the mailbox has no such folder.</summary>
        public FolderInfo GetFolder(string mailboxId, string folderId, CancellationToken ct)
        {
            string op = "<m:GetFolder>" + FolderShape + "<m:FolderIds>" + FolderRef(mailboxId, folderId) + "</m:FolderIds></m:GetFolder>";
            XElement msg = Single(Call(mailboxId, op, true, ct), "GetFolder", mailboxId);
            XElement f = msg.Element(M + "Folders")?.Elements().FirstOrDefault();
            if (f == null) throw new GraphException(404, "ErrorFolderNotFound", "GetFolder: Exchange answered without the folder.", Options.Url);
            return ParseFolder(f);
        }

        /// <summary>
        /// Every folder of the mailbox below the top of what the user sees (Deep), with the well-known names of the primary mailbox. The folders of the
        /// first level keep the id of the top as parent (it is not in the list, as with Graph).
        /// </summary>
        public List<FolderInfo> GetAllFolders(string mailboxId, CancellationToken ct, Action<int> report)
        {
            List<FolderInfo> all = FindFolders(mailboxId, null, true, ct);
            if (report != null) report(all.Count);
            if (!EwsMailbox.IsArchive(mailboxId))
            {
                List<FolderInfo> known = GetFolders(mailboxId, WellKnownNames.Select(n => Distinguished(n, mailboxId)).ToList(), ct);
                var byId = all.Where(f => f.Id != null).GroupBy(f => f.Id, StringComparer.Ordinal).ToDictionary(g => g.Key, g => g.First(), StringComparer.Ordinal);
                for (int i = 0; i < known.Count && i < WellKnownNames.Length; i++)
                {
                    FolderInfo f;
                    if (known[i] != null && known[i].Id != null && byId.TryGetValue(known[i].Id, out f)) f.WellKnownName = WellKnownNames[i];
                }
            }
            return all;
        }

        /// <summary>Creates one folder below another (null: at the top of the mailbox). The folder class decides its kind (calendar, contacts, tasks, mail).</summary>
        public FolderInfo CreateFolder(string mailboxId, string displayName, string parentFolderId, string type, CancellationToken ct)
        {
            string cls = string.IsNullOrEmpty(type) ? "IPF.Note" : type;
            // a calendar, contacts or tasks folder is created by its element, which sets its class (Exchange refuses a FolderClass on it: ErrorNoFolderClassOverride);
            // any other class, a sub-class such as IPF.Appointment.Birthday included, is a generic Folder with its FolderClass
            string element = string.Equals(cls, "IPF.Appointment", StringComparison.OrdinalIgnoreCase) ? "CalendarFolder"
                : string.Equals(cls, "IPF.Contact", StringComparison.OrdinalIgnoreCase) ? "ContactsFolder"
                : string.Equals(cls, "IPF.Task", StringComparison.OrdinalIgnoreCase) ? "TasksFolder" : "Folder";
            string classElement = element == "Folder" ? "<t:FolderClass>" + X(cls) + "</t:FolderClass>" : "";
            string op = "<m:CreateFolder><m:ParentFolderId>" + FolderRef(mailboxId, parentFolderId) + "</m:ParentFolderId><m:Folders>"
                + "<t:" + element + ">" + classElement + "<t:DisplayName>" + X(displayName) + "</t:DisplayName></t:" + element + "></m:Folders></m:CreateFolder>";
            XElement msg = Single(Call(mailboxId, op, false, ct), "CreateFolder '" + displayName + "'", mailboxId);
            XElement f = msg.Element(M + "Folders")?.Elements().FirstOrDefault();
            XElement id = f == null ? null : f.Element(T + "FolderId");
            if (id == null) throw new GraphException(500, "EwsAnswerUnreadable", "CreateFolder '" + displayName + "': Exchange answered without the id of the folder.", Options.Url);
            return new FolderInfo { Id = (string)id.Attribute("Id"), ParentFolderId = parentFolderId, DisplayName = displayName, Type = cls };
        }

        // ---------------------------------------------------------------------------------------------
        //  Items
        // ---------------------------------------------------------------------------------------------

        /// <summary>The items of a folder (not the hidden ones), with the properties the reconciliation compares: size, creation and change times.</summary>
        public IEnumerable<ItemInfo> EnumerateItems(string mailboxId, string folderId, int pageSize, CancellationToken ct)
        {
            int size = pageSize > 0 ? Math.Min(pageSize, 1000) : Options.PageSize;
            for (int offset = 0; ; )
            {
                ct.ThrowIfCancellationRequested();
                string op = "<m:FindItem Traversal=\"Shallow\"><m:ItemShape><t:BaseShape>IdOnly</t:BaseShape><t:AdditionalProperties>"
                    + "<t:FieldURI FieldURI=\"item:ItemClass\"/><t:FieldURI FieldURI=\"item:Size\"/><t:FieldURI FieldURI=\"item:DateTimeCreated\"/><t:FieldURI FieldURI=\"item:LastModifiedTime\"/>"
                    + "<t:FieldURI FieldURI=\"item:DateTimeReceived\"/></t:AdditionalProperties></m:ItemShape><m:IndexedPageItemView MaxEntriesReturned=\"" + size + "\" Offset=\"" + offset + "\" BasePoint=\"Beginning\"/>"
                    + "<m:ParentFolderIds>" + FolderRef(mailboxId, folderId) + "</m:ParentFolderIds></m:FindItem>";
                XElement msg = Single(Call(mailboxId, op, true, ct), "FindItem", mailboxId);
                XElement root = msg.Element(M + "RootFolder");
                if (root == null) yield break;
                var page = new List<ItemInfo>();
                XElement items = root.Element(T + "Items");
                if (items != null)
                    foreach (XElement it in items.Elements())
                    {
                        XElement id = it.Element(T + "ItemId");
                        long bytes;
                        long.TryParse((string)it.Element(T + "Size"), NumberStyles.Integer, CultureInfo.InvariantCulture, out bytes);
                        page.Add(new ItemInfo
                        {
                            MailboxId = mailboxId,
                            Id = id == null ? null : (string)id.Attribute("Id"),
                            ChangeKey = id == null ? null : (string)id.Attribute("ChangeKey"),
                            Type = (string)it.Element(T + "ItemClass"),
                            Size = bytes,
                            Created = Date((string)it.Element(T + "DateTimeCreated")),
                            Modified = Date((string)it.Element(T + "LastModifiedTime")),
                            Received = Date((string)it.Element(T + "DateTimeReceived"))
                        });
                    }
                foreach (ItemInfo i in page) yield return i;
                bool last = string.Equals((string)root.Attribute("IncludesLastItemInRange"), "true", StringComparison.OrdinalIgnoreCase);
                int next;
                if (last || page.Count == 0) yield break;
                offset = int.TryParse((string)root.Attribute("IndexedPagingOffset"), NumberStyles.Integer, CultureInfo.InvariantCulture, out next) && next > offset ? next : offset + page.Count;
            }
        }

        static DateTimeOffset? Date(string s)
        {
            DateTimeOffset d;
            return !string.IsNullOrEmpty(s) && DateTimeOffset.TryParse(s, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal, out d) ? d : (DateTimeOffset?)null;
        }

        /// <summary>The streams of up to 20 items (ExportItems), each written to a file of <paramref name="directory"/> as the Graph export writes them.</summary>
        public List<ExportEntry> ExportItems(string mailboxId, IList<string> itemIds, string directory, int indexBase, CancellationToken ct)
        {
            string envelope = Head(mailboxId) + "<m:ExportItems><m:ItemIds>" + string.Concat(itemIds.Select(i => "<t:ItemId Id=\"" + X(i) + "\"/>")) + "</m:ItemIds></m:ExportItems>" + Tail;
            var result = new List<ExportEntry>();
            using (HttpResponseMessage resp = Send(mailboxId, () => new StringContent(envelope, Encoding.UTF8, "text/xml"), true, ct, HttpCompletionOption.ResponseHeadersRead))
            using (Stream s = Transport.ReadBody(resp, ct))
            using (XmlReader r = XmlReader.Create(s, new XmlReaderSettings { IgnoreWhitespace = true, DtdProcessing = DtdProcessing.Prohibit }))
            {
                int index = indexBase;
                var chunk = new char[Base64TextWriter.ChunkChars];
                while (r.Read())
                {
                    if (r.NodeType != XmlNodeType.Element || r.LocalName != "ExportItemsResponseMessage") continue;
                    var entry = new ExportEntry { Index = index, ExportUrl = Options.Url, ItemId = index - indexBase < itemIds.Count ? itemIds[index - indexBase] : null };
                    index++;
                    bool error = r.GetAttribute("ResponseClass") == "Error";
                    int depth = r.Depth;
                    if (r.IsEmptyElement) { result.Add(entry); continue; }
                    r.Read();
                    while (!r.EOF && !(r.NodeType == XmlNodeType.EndElement && r.Depth == depth))
                    {
                        if (r.NodeType != XmlNodeType.Element) { r.Read(); continue; }
                        if (r.LocalName == "ResponseCode") { string code = r.ReadElementContentAsString(); if (error) entry.ErrorCode = code; continue; }
                        if (r.LocalName == "MessageText") { string text = r.ReadElementContentAsString(); if (error) entry.ErrorMessage = text; continue; }
                        if (r.LocalName == "ItemId") { entry.ItemId = r.GetAttribute("Id") ?? entry.ItemId; r.Read(); continue; }
                        if (r.LocalName != "Data" || r.IsEmptyElement) { r.Read(); continue; }
                        {
                            string path = Path.Combine(directory, ExportResponseReader.SafeName(entry.Index, entry.ItemId ?? "item"));
                            string invalid = null;
                            int dataDepth = r.Depth;
                            using (var file = new FileStream(path, FileMode.Create, FileAccess.Write, FileShare.None, 81920))
                            using (var hash = IncrementalHash.CreateHash(HashAlgorithmName.SHA256))
                            {
                                var decoder = new Base64TextWriter(file, hash);
                                try
                                {
                                    Base64TextWriter.ReadElement(r, decoder, chunk);
                                    entry.Bytes = decoder.Bytes;
                                    entry.Sha256 = Convert.ToHexString(hash.GetHashAndReset()).ToLowerInvariant();
                                }
                                catch (FormatException ex)
                                {
                                    // the data of this item cannot be trusted: the item fails, the other items of the answer are read on
                                    invalid = ex.Message;
                                    Base64TextWriter.SkipElement(r, dataDepth);
                                }
                            }
                            if (invalid == null) entry.FilePath = path;
                            else
                            {
                                try { File.Delete(path); } catch (IOException) { }
                                entry.ErrorCode = "EwsDataInvalid";
                                entry.ErrorMessage = "Exchange answered data that is not valid base64 (" + invalid + "): the item was not written.";
                            }
                        }
                    }
                    if (error && entry.ErrorCode == null) entry.ErrorCode = "Error";
                    result.Add(entry);
                }
            }
            return result;
        }

        /// <summary>
        /// Creates one item from its FastTransfer stream (UploadItems, CreateAction CreateNew): the body is the envelope around the base64 of the stream, written in
        /// pieces with an exact length (the memory used does not depend on the size of the item). Not sent again after an answer that is not a refusal: the item may exist.
        /// </summary>
        public ImportResult UploadItem(string mailboxId, string folderId, Func<Stream> open, long size, CancellationToken ct)
        {
            if (string.IsNullOrEmpty(folderId)) throw new ArgumentException("UploadItems needs the id of the target folder.");
            byte[] prefix = Encoding.UTF8.GetBytes(Head(mailboxId) + "<m:UploadItems><m:Items><t:Item CreateAction=\"CreateNew\"><t:ParentFolderId Id=\"" + X(folderId) + "\"/><t:Data>");
            byte[] suffix = Encoding.UTF8.GetBytes("</t:Data></t:Item></m:Items></m:UploadItems>" + Tail);
            var watch = System.Diagnostics.Stopwatch.StartNew();
            XDocument doc;
            using (HttpResponseMessage resp = Send(mailboxId, () => new ImportContent(prefix, open, size, suffix, "text/xml"), false, ct))
            {
                // a 2xx answer: the request was taken; an answer that cannot be read is Unknown (status 0), never "nothing created"
                try
                {
                    using (Stream s = resp.Content.ReadAsStreamAsync().GetAwaiter().GetResult()) doc = XDocument.Load(s);
                }
                catch (Exception ex) when (!(ex is OperationCanceledException))
                { throw new GraphException(0, "ImportAnswerUnreadable", "UploadItems answered " + (int)resp.StatusCode + " but its answer could not be read (" + ex.Message + "): the item may have been created.", Options.Url); }
            }
            watch.Stop();
            XElement msg = Single(doc, "UploadItems", mailboxId);
            XElement id = msg.Descendants().FirstOrDefault(e => e.Name.LocalName == "ItemId");
            return new ImportResult
            {
                ItemId = id == null ? null : (string)id.Attribute("Id"),
                ChangeKey = id == null ? null : (string)id.Attribute("ChangeKey"),
                Bytes = size, Seconds = watch.Elapsed.TotalSeconds
            };
        }

        // ---------------------------------------------------------------------------------------------
        //  Browse: the rows of a folder and the preview of an item
        // ---------------------------------------------------------------------------------------------

        const string RowProperties = "<t:FieldURI FieldURI=\"item:ItemClass\"/><t:FieldURI FieldURI=\"item:Subject\"/><t:FieldURI FieldURI=\"item:DateTimeReceived\"/><t:FieldURI FieldURI=\"item:DateTimeSent\"/>"
            + "<t:FieldURI FieldURI=\"item:DateTimeCreated\"/><t:FieldURI FieldURI=\"item:LastModifiedTime\"/><t:FieldURI FieldURI=\"item:Size\"/><t:FieldURI FieldURI=\"item:HasAttachments\"/>"
            + "<t:FieldURI FieldURI=\"item:Importance\"/><t:FieldURI FieldURI=\"item:Sensitivity\"/><t:FieldURI FieldURI=\"item:Categories\"/><t:FieldURI FieldURI=\"item:IsDraft\"/>"
            + "<t:FieldURI FieldURI=\"item:ConversationId\"/><t:FieldURI FieldURI=\"item:Flag\"/><t:FieldURI FieldURI=\"message:From\"/><t:FieldURI FieldURI=\"message:IsRead\"/>"
            + "<t:FieldURI FieldURI=\"message:InternetMessageId\"/>";

        static string Camel(string s) { return string.IsNullOrEmpty(s) ? s : char.ToLowerInvariant(s[0]) + s.Substring(1); }

        static bool? Flag(XElement parent, string name)
        {
            string v = (string)parent.Element(T + name);
            return v == null ? (bool?)null : string.Equals(v, "true", StringComparison.OrdinalIgnoreCase);
        }

        static BrowseRecipient Recipient(XElement mailbox)
        {
            if (mailbox == null) return null;
            return new BrowseRecipient { Name = (string)mailbox.Element(T + "Name"), Address = (string)mailbox.Element(T + "EmailAddress") };
        }

        static List<BrowseRecipient> Recipients(XElement item, string name)
        {
            var list = new List<BrowseRecipient>();
            XElement holder = item.Element(T + name);
            if (holder != null) foreach (XElement m in holder.Elements(T + "Mailbox")) { BrowseRecipient r = Recipient(m); if (r != null) list.Add(r); }
            return list;
        }

        /// <summary>The names EWS gives a list of recipients as one text ("Adele Vance; Alex Wilber"): how many there are.</summary>
        static int NameCount(string display)
        {
            return string.IsNullOrWhiteSpace(display) ? 0 : display.Split(new[] { ';' }, StringSplitOptions.RemoveEmptyEntries).Length;
        }

        static BrowseItem ParseRow(XElement it, string folderId)
        {
            XElement id = it.Element(T + "ItemId");
            long size;
            if (!long.TryParse((string)it.Element(T + "Size"), NumberStyles.Integer, CultureInfo.InvariantCulture, out size)) size = -1;
            var row = new BrowseItem
            {
                Id = id == null ? null : (string)id.Attribute("Id"), ChangeKey = id == null ? null : (string)id.Attribute("ChangeKey"), FolderId = folderId, Source = MailboxBrowser.EwsApi,
                ItemClass = (string)it.Element(T + "ItemClass"), Subject = (string)it.Element(T + "Subject"),
                Received = Date((string)it.Element(T + "DateTimeReceived")), Sent = Date((string)it.Element(T + "DateTimeSent")),
                Created = Date((string)it.Element(T + "DateTimeCreated")), Modified = Date((string)it.Element(T + "LastModifiedTime")),
                Size = size, HasAttachments = Flag(it, "HasAttachments"), IsRead = Flag(it, "IsRead"), IsDraft = Flag(it, "IsDraft"),
                Importance = Camel((string)it.Element(T + "Importance")), Sensitivity = Camel((string)it.Element(T + "Sensitivity")),
                InternetMessageId = (string)it.Element(T + "InternetMessageId")
            };
            XElement conversation = it.Element(T + "ConversationId");
            if (conversation != null) row.ConversationId = (string)conversation.Attribute("Id");
            XElement flag = it.Element(T + "Flag");
            if (flag != null) row.FlagStatus = Camel((string)flag.Element(T + "FlagStatus"));
            XElement categories = it.Element(T + "Categories");
            if (categories != null) row.Categories = categories.Elements(T + "String").Select(x => (string)x).Where(x => x != null).ToArray();
            XElement from = it.Element(T + "From");
            BrowseRecipient sender = from == null ? null : Recipient(from.Element(T + "Mailbox"));
            if (sender != null) { row.FromName = sender.Name; row.FromAddress = sender.Address; }
            string to = (string)it.Element(T + "DisplayTo"), cc = (string)it.Element(T + "DisplayCc");
            if (to != null || cc != null) { row.ToCount = NameCount(to); row.CcCount = NameCount(cc); }
            return row;
        }

        static string SortFieldOf(BrowseSort sort, out bool descending)
        {
            descending = sort == BrowseSort.ReceivedDescending || sort == BrowseSort.SentDescending || sort == BrowseSort.SubjectDescending;
            switch (sort)
            {
                case BrowseSort.SentAscending: case BrowseSort.SentDescending: return "item:DateTimeSent";
                case BrowseSort.SubjectAscending: case BrowseSort.SubjectDescending: return "item:Subject";
                default: return "item:DateTimeReceived";
            }
        }

        /// <summary>
        /// One page of the rows of a folder for the browse view, in the order asked (FindItem with a sort order): subject, sender, dates, size, flags. The number of recipients comes from the names
        /// the folder listing gives (DisplayTo, DisplayCc). <paramref name="next"/> is the offset of the next page, -1 after the last one.
        /// </summary>
        public List<BrowseItem> ListRows(string mailboxId, string folderId, int offset, int pageSize, BrowseSort sort, bool recipients, out int next, CancellationToken ct)
        {
            bool descending;
            string field = SortFieldOf(sort, out descending);
            string op = "<m:FindItem Traversal=\"Shallow\"><m:ItemShape><t:BaseShape>IdOnly</t:BaseShape><t:AdditionalProperties>" + RowProperties
                + (recipients ? "<t:FieldURI FieldURI=\"item:DisplayTo\"/><t:FieldURI FieldURI=\"item:DisplayCc\"/>" : "")
                + "</t:AdditionalProperties></m:ItemShape><m:IndexedPageItemView MaxEntriesReturned=\"" + pageSize + "\" Offset=\"" + offset + "\" BasePoint=\"Beginning\"/>"
                + "<m:SortOrder><t:FieldOrder Order=\"" + (descending ? "Descending" : "Ascending") + "\"><t:FieldURI FieldURI=\"" + field + "\"/></t:FieldOrder></m:SortOrder>"
                + "<m:ParentFolderIds>" + FolderRef(mailboxId, folderId) + "</m:ParentFolderIds></m:FindItem>";
            XElement msg = Single(Call(mailboxId, op, true, ct), "FindItem", mailboxId);
            XElement root = msg.Element(M + "RootFolder");
            var rows = new List<BrowseItem>();
            next = -1;
            if (root == null) return rows;
            XElement items = root.Element(T + "Items");
            if (items != null) foreach (XElement it in items.Elements()) rows.Add(ParseRow(it, folderId));
            bool last = string.Equals((string)root.Attribute("IncludesLastItemInRange"), "true", StringComparison.OrdinalIgnoreCase);
            int paged;
            if (!last && rows.Count > 0) next = int.TryParse((string)root.Attribute("IndexedPagingOffset"), NumberStyles.Integer, CultureInfo.InvariantCulture, out paged) && paged > offset ? paged : offset + rows.Count;
            return rows;
        }

        /// <summary>
        /// The header fields, an excerpt of the text body and the attachments of one item (GetItem). The attached items are listed by name: reading them takes one more request each, which
        /// the preview of a store does after the export.
        /// </summary>
        public BrowsePreview GetPreview(string mailboxId, BrowseItem row, BrowsePreviewOptions options, CancellationToken ct)
        {
            string op = "<m:GetItem><m:ItemShape><t:BaseShape>IdOnly</t:BaseShape><t:IncludeMimeContent>false</t:IncludeMimeContent>" + (options.BodyChars > 0 ? "<t:BodyType>Text</t:BodyType>" : "")
                + "<t:AdditionalProperties>" + RowProperties + "<t:FieldURI FieldURI=\"item:Preview\"/>"
                + "<t:FieldURI FieldURI=\"message:ToRecipients\"/><t:FieldURI FieldURI=\"message:CcRecipients\"/><t:FieldURI FieldURI=\"message:BccRecipients\"/><t:FieldURI FieldURI=\"message:ReplyTo\"/>"
                + (options.BodyChars > 0 ? "<t:FieldURI FieldURI=\"item:Body\"/>" : "") + (options.Attachments ? "<t:FieldURI FieldURI=\"item:Attachments\"/>" : "")
                + "</t:AdditionalProperties></m:ItemShape><m:ItemIds><t:ItemId Id=\"" + X(row.Id) + "\"/></m:ItemIds></m:GetItem>";
            XElement msg = Single(Call(mailboxId, op, true, ct), "GetItem", mailboxId);
            XElement it = msg.Element(M + "Items")?.Elements().FirstOrDefault();
            if (it == null) throw new GraphException(404, "ErrorItemNotFound", "GetItem: Exchange answered without the item.", Options.Url);
            BrowseItem full = ParseRow(it, row.FolderId);
            if (full.Size < 0) full.Size = row.Size;
            var preview = new BrowsePreview { Header = full, Source = MailboxBrowser.EwsApi };
            preview.To = Recipients(it, "ToRecipients"); preview.Cc = Recipients(it, "CcRecipients"); preview.Bcc = Recipients(it, "BccRecipients"); preview.ReplyTo = Recipients(it, "ReplyTo");
            full.ToCount = preview.To.Count; full.CcCount = preview.Cc.Count;
            preview.BodyPreview = (string)it.Element(T + "Preview");
            if (options.BodyChars > 0)
            {
                string text = ((string)it.Element(T + "Body") ?? "").Replace("\r\n", "\n").Trim();
                if (text.Length > options.BodyChars) { text = text.Substring(0, options.BodyChars); preview.BodyTrimmed = true; }
                preview.BodyText = text;
            }
            XElement attachments = it.Element(T + "Attachments");
            if (options.Attachments && attachments != null)
                foreach (XElement a in attachments.Elements())
                {
                    long size;
                    long.TryParse((string)a.Element(T + "Size"), NumberStyles.Integer, CultureInfo.InvariantCulture, out size);
                    string kind = a.Name.LocalName == "ItemAttachment" ? "item" : a.Name.LocalName == "ReferenceAttachment" ? "reference" : "file";
                    XElement aid = a.Element(T + "AttachmentId");
                    preview.Attachments.Add(new BrowseAttachment
                    {
                        Id = aid == null ? null : (string)aid.Attribute("Id"), Name = (string)a.Element(T + "Name"), ContentType = (string)a.Element(T + "ContentType"), Size = size,
                        IsInline = string.Equals((string)a.Element(T + "IsInline"), "true", StringComparison.OrdinalIgnoreCase), Kind = kind
                    });
                }
            return preview;
        }

        /// <summary>The MIME of a message (GetItem with IncludeMimeContent) written to <paramref name="dest"/> as it is read from the answer: the memory used does not depend on the size of the message.</summary>
        public void WriteMime(string mailboxId, string itemId, Stream dest, CancellationToken ct)
        {
            string envelope = Head(mailboxId) + "<m:GetItem><m:ItemShape><t:BaseShape>IdOnly</t:BaseShape><t:IncludeMimeContent>true</t:IncludeMimeContent></m:ItemShape>"
                + "<m:ItemIds><t:ItemId Id=\"" + X(itemId) + "\"/></m:ItemIds></m:GetItem>" + Tail;
            string code = null, text = null;
            bool written = false;
            using (HttpResponseMessage resp = Send(mailboxId, () => new StringContent(envelope, Encoding.UTF8, "text/xml"), true, ct, HttpCompletionOption.ResponseHeadersRead))
            using (Stream s = Transport.ReadBody(resp, ct))
            using (XmlReader r = XmlReader.Create(s, new XmlReaderSettings { IgnoreWhitespace = true, DtdProcessing = DtdProcessing.Prohibit }))
            {
                r.Read();
                while (!r.EOF)
                {
                    if (r.NodeType == XmlNodeType.Element && r.LocalName == "ResponseCode") { code = r.ReadElementContentAsString(); continue; }
                    if (r.NodeType == XmlNodeType.Element && r.LocalName == "MessageText") { text = r.ReadElementContentAsString(); continue; }
                    if (r.NodeType == XmlNodeType.Element && r.LocalName == "MimeContent" && !r.IsEmptyElement)
                    {
                        var buffer = new byte[48 * 1024];
                        int n;
                        while ((n = r.ReadElementContentAsBase64(buffer, 0, buffer.Length)) > 0) dest.Write(buffer, 0, n);
                        written = true;
                        break;
                    }
                    r.Read();
                }
            }
            if (written) return;
            if (code != null && code != "NoError") throw new GraphException(StatusFor(code), code, "GetItem -> " + code + ": " + Explain(code, text ?? code, mailboxId), Options.Url);
            throw new GraphException(0, "EwsAnswerUnreadable", "GetItem: Exchange answered without the MIME content of the message.", Options.Url);
        }

        /// <summary>Signs in and opens the top of the mailbox: the account, the way to the mailbox and the mailbox itself are right. Returns the folder at the top.</summary>
        public FolderInfo Check(string mailboxId, CancellationToken ct = default(CancellationToken))
        {
            try { return GetFolder(mailboxId, null, ct); }
            catch (GraphException ex) when (!Options.Impersonate && !EwsMailbox.IsArchive(mailboxId) && (ex.ErrorCode == "ErrorItemNotFound" || ex.ErrorCode == "ErrorFolderNotFound"))
            {
                // without FullAccess, Exchange answers that the root folder of another mailbox does not exist
                throw new GraphException(403, ex.ErrorCode, AccountText + " cannot open the mailbox " + EwsMailbox.Address(mailboxId) + ": with " + Options.AccessParameter + " FullAccess it needs FullAccess on it "
                    + "(Add-MailboxPermission <mailbox> -User <account> -AccessRights FullAccess -AutoMapping $false; it can take some minutes to apply), or use impersonation. " + ex.Message, ex.Url);
            }
        }
    }
}
