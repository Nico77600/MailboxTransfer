// =============================================================================
//  Mailbox Transfer - fake Exchange Server (Exchange Web Services) for the tests, no network
// -----------------------------------------------------------------------------
//  An HttpMessageHandler that answers the EWS requests of EwsClient for a few in-memory mailboxes: FindFolder, GetFolder, FindItem, GetItem (properties and MIME content),
//  ExportItems, UploadItems, CreateFolder. A mailbox is named by its address, its In-Place archive by "<address>#archive"; the mailbox of a request comes from the header
//  X-AnchorMailbox (what the client sends for every call). It can refuse the impersonation or the access, lose the archive, fail like a front end that finds no server,
//  and it keeps the list of the requests it saw. Thread-safe (the engines call it from several workers).
// =============================================================================
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Xml.Linq;

namespace MailboxTransfer.Tests
{
    public sealed class FakeEwsFolder
    {
        public string Id, Name, ParentId, Class = "IPF.Note", WellKnown, Mailbox;
        /// <summary>Not under the top of the mailbox (Recoverable Items): reachable by its distinguished name and by id.</summary>
        public bool Hidden;
    }

    public sealed class FakeEwsItem
    {
        public string Id, FolderId, ChangeKey = "ck1", Class = "IPM.Note", Subject = "", FromName, FromAddress, Body = "", Mime;
        public byte[] Data;
        /// <summary>DateTimeReceived: null for an item that has none (a calendar item, a draft).</summary>
        public DateTime? ReceivedUtc;
        public DateTime CreatedUtc = new DateTime(2026, 10, 28, 9, 0, 0, DateTimeKind.Utc);
        public List<string> To = new List<string>();
        public List<Tuple<string, long>> Attachments = new List<Tuple<string, long>>();
    }

    public sealed class FakeEwsRequest
    {
        public string Operation, Mailbox, Impersonated, Folder;
        public override string ToString() { return Operation + " " + Mailbox + (Impersonated == null ? "" : " as " + Impersonated) + (Folder == null ? "" : " " + Folder); }
    }

    public sealed class FakeEwsService : HttpMessageHandler
    {
        static readonly XNamespace S = "http://schemas.xmlsoap.org/soap/envelope/";
        static readonly XNamespace T = "http://schemas.microsoft.com/exchange/services/2006/types";
        static readonly XNamespace M = "http://schemas.microsoft.com/exchange/services/2006/messages";

        readonly object _lock = new object();
        readonly Dictionary<string, List<FakeEwsFolder>> _folders = new Dictionary<string, List<FakeEwsFolder>>(StringComparer.OrdinalIgnoreCase);
        readonly Dictionary<string, List<FakeEwsItem>> _items = new Dictionary<string, List<FakeEwsItem>>(StringComparer.OrdinalIgnoreCase);
        int _created;

        /// <summary>Every request the service saw, in order.</summary>
        public readonly List<FakeEwsRequest> Requests = new List<FakeEwsRequest>();
        /// <summary>The name of the server (the host of the URL the client was given), for the messages of the tests.</summary>
        public string Name = "mail.contoso.com";
        /// <summary>Entries of a FindFolder and a FindItem page (the client asks 500).</summary>
        public int PageSize = 500;
        /// <summary>The account may not impersonate: ErrorImpersonateUserDenied for a request that carries ExchangeImpersonation.</summary>
        public bool DenyImpersonation;
        /// <summary>Without impersonation the account has no right on the mailbox: ErrorAccessDenied, whatever the folder.</summary>
        public bool DenyFullAccess;
        /// <summary>A front end that finds no server for the mailbox: HTTP 500, empty body, X-CasErrorCode ServerLocatorError.</summary>
        public bool ServerLocatorError;
        /// <summary>Ids of items whose export is refused (ErrorItemNotFound).</summary>
        public readonly HashSet<string> FailExport = new HashSet<string>(StringComparer.Ordinal);
        /// <summary>UploadItems answers this code (nothing is created) while it is set.</summary>
        public string UploadError;
        /// <summary>The next UploadItems create their item, and the front end answers 503 without a word: it lost the mailbox server before its answer.</summary>
        public int LoseAnswers;
        /// <summary>The next requests answered 401 (the sign-in refused): this many of them, whatever the way the client signs in. int.MaxValue: every request.</summary>
        public int RefuseNext;
        /// <summary>Every request that signs in with Negotiate is answered 401 (a Kerberos that the server cannot validate); those that sign in with NTLM only are served.</summary>
        public bool RefuseNegotiate;
        /// <summary>The schemes a 401 offers in WWW-Authenticate.</summary>
        public string[] Challenge = { "Negotiate", "NTLM" };
        /// <summary>Requests answered 401, requests that signed in with NTLM only, requests that signed in with Negotiate (all the requests seen).</summary>
        public int Unauthorized, NtlmRequests, NegotiateRequests;
        /// <summary>The base64 of an exported item is cut in lines of 76 characters.</summary>
        public bool LineBreaks;
        /// <summary>Ids of items whose exported data is not base64.</summary>
        public readonly HashSet<string> CorruptExport = new HashSet<string>(StringComparer.Ordinal);

        public string AddMailbox(string key)
        {
            lock (_lock)
            {
                if (_folders.ContainsKey(key)) return key;
                _folders[key] = new List<FakeEwsFolder>
                {
                    new FakeEwsFolder { Id = "ROOT:" + key, Name = "Top of Information Store", Mailbox = key, Hidden = true },
                    new FakeEwsFolder { Id = "RECOVERABLE:" + key, Name = "Recoverable Items", Mailbox = key, Hidden = true }
                };
                _items[key] = new List<FakeEwsItem>();
                return key;
            }
        }

        public FakeEwsFolder AddFolder(string key, string id, string name, string parentId = null, string cls = "IPF.Note", string wellKnown = null)
        {
            lock (_lock)
            {
                var f = new FakeEwsFolder { Id = id, Name = name, ParentId = string.IsNullOrEmpty(parentId) ? "ROOT:" + key : parentId, Class = string.IsNullOrEmpty(cls) ? "IPF.Note" : cls, WellKnown = string.IsNullOrEmpty(wellKnown) ? null : wellKnown, Mailbox = key };
                _folders[key].Add(f);
                return f;
            }
        }

        /// <summary>A folder of Recoverable Items (below its root).</summary>
        public FakeEwsFolder AddRecoverable(string key, string id, string name)
        {
            lock (_lock)
            {
                var f = new FakeEwsFolder { Id = id, Name = name, ParentId = "RECOVERABLE:" + key, Mailbox = key, Hidden = true };
                _folders[key].Add(f);
                return f;
            }
        }

        public FakeEwsItem AddItem(string key, string folderId, string id, byte[] data, string subject = "", DateTime? receivedUtc = null, string cls = "IPM.Note", DateTime? createdUtc = null)
        {
            lock (_lock)
            {
                var i = new FakeEwsItem { Id = id, FolderId = folderId, Data = data, Subject = subject, ReceivedUtc = receivedUtc, Class = cls };
                if (createdUtc.HasValue) i.CreatedUtc = createdUtc.Value;
                _items[key].Add(i);
                return i;
            }
        }

        public FakeEwsItem[] ItemsOf(string key, string folderId = null)
        {
            lock (_lock) return _items[key].Where(i => folderId == null || i.FolderId == folderId).ToArray();
        }

        public FakeEwsFolder[] FoldersOf(string key) { lock (_lock) return _folders[key].ToArray(); }

        /// <summary>The path of a folder from the top of the mailbox ("Inbox/Projects"; "Recoverable Items/Deletions").</summary>
        public string PathOf(string key, string folderId)
        {
            lock (_lock)
            {
                var names = new List<string>();
                FakeEwsFolder f = _folders[key].FirstOrDefault(x => x.Id == folderId);
                while (f != null && !f.Id.StartsWith("ROOT:"))
                {
                    names.Insert(0, f.Name);
                    string parent = f.ParentId;
                    f = _folders[key].FirstOrDefault(x => x.Id == parent);
                }
                return string.Join("/", names);
            }
        }

        public int Count(string operation) { lock (_lock) return Requests.Count(r => r.Operation == operation); }

        // ---------------------------------------------------------------------------------------------

        static HttpResponseMessage Xml(string body, HttpStatusCode status = HttpStatusCode.OK)
        {
            return new HttpResponseMessage(status) { Content = new StringContent("<?xml version=\"1.0\" encoding=\"utf-8\"?>" + body, Encoding.UTF8, "text/xml") };
        }

        static string Wrap(string operation, string messages)
        {
            return "<s:Envelope xmlns:s=\"" + S + "\"><s:Body><m:" + operation + "Response xmlns:m=\"" + M + "\" xmlns:t=\"" + T + "\"><m:ResponseMessages>" + messages + "</m:ResponseMessages></m:" + operation + "Response></s:Body></s:Envelope>";
        }

        static string Error(string operation, string code, string text)
        {
            return "<m:" + operation + "ResponseMessage ResponseClass=\"Error\"><m:MessageText>" + System.Security.SecurityElement.Escape(text) + "</m:MessageText><m:ResponseCode>" + code + "</m:ResponseCode><m:DescriptiveLinkKey>0</m:DescriptiveLinkKey></m:" + operation + "ResponseMessage>";
        }

        static string Success(string operation, string inner)
        {
            return "<m:" + operation + "ResponseMessage ResponseClass=\"Success\"><m:ResponseCode>NoError</m:ResponseCode>" + inner + "</m:" + operation + "ResponseMessage>";
        }

        static string Iso(DateTime utc) { return utc.ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", System.Globalization.CultureInfo.InvariantCulture); }

        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken ct)
        {
            string body = request.Content == null ? "" : request.Content.ReadAsStringAsync().GetAwaiter().GetResult();
            bool ntlm;
            request.Options.TryGetValue(new HttpRequestOptionsKey<bool>("MailboxTransfer.EwsNtlm"), out ntlm);
            lock (_lock)
            {
                if (ntlm) NtlmRequests++; else NegotiateRequests++;
                if (RefuseNext > 0 || (RefuseNegotiate && !ntlm))
                {
                    if (RefuseNext > 0 && RefuseNext != int.MaxValue) RefuseNext--;
                    Unauthorized++;
                    var refused = new HttpResponseMessage(HttpStatusCode.Unauthorized) { Content = new StringContent("") };
                    foreach (string scheme in Challenge) refused.Headers.WwwAuthenticate.Add(new System.Net.Http.Headers.AuthenticationHeaderValue(scheme));
                    return Task.FromResult(refused);
                }
            }
            string anchor = null;
            IEnumerable<string> values;
            if (request.Headers.TryGetValues("X-AnchorMailbox", out values)) anchor = values.FirstOrDefault();
            if (ServerLocatorError)
            {
                var failed = new HttpResponseMessage(HttpStatusCode.InternalServerError) { Content = new StringContent("") };
                failed.Headers.Add("X-CasErrorCode", "ServerLocatorError");
                return Task.FromResult(failed);
            }
            XDocument doc;
            try { doc = XDocument.Parse(body); }
            catch (Exception) { return Task.FromResult(Xml("<error/>", HttpStatusCode.BadRequest)); }
            XElement op = doc.Descendants(S + "Body").First().Elements().First();
            string impersonated = (string)doc.Descendants(T + "ExchangeImpersonation").Descendants(T + "SmtpAddress").FirstOrDefault();
            lock (_lock)
            {
                var record = new FakeEwsRequest { Operation = op.Name.LocalName, Mailbox = anchor, Impersonated = impersonated };
                Requests.Add(record);
                if (impersonated != null && DenyImpersonation) return Task.FromResult(Xml(Wrap(op.Name.LocalName, Error(op.Name.LocalName, "ErrorImpersonateUserDenied", "The account does not have permission to impersonate the requested user."))));
                if (impersonated == null && DenyFullAccess) return Task.FromResult(Xml(Wrap(op.Name.LocalName, Error(op.Name.LocalName, "ErrorAccessDenied", "Access is denied. Check credentials and try again."))));
                string xml;
                switch (op.Name.LocalName)
                {
                    case "FindFolder": xml = FindFolder(op, anchor, impersonated, record); break;
                    case "GetFolder": xml = GetFolder(op, anchor, impersonated, record); break;
                    case "FindItem": xml = FindItem(op, anchor, impersonated, record); break;
                    case "GetItem": xml = GetItem(op, anchor); break;
                    case "ExportItems": xml = ExportItems(op); break;
                    case "UploadItems":
                        xml = UploadItems(op);
                        if (LoseAnswers > 0) { LoseAnswers--; return Task.FromResult(new HttpResponseMessage(HttpStatusCode.ServiceUnavailable) { Content = new StringContent("") }); }
                        break;
                    case "CreateFolder": xml = CreateFolder(op, anchor, impersonated, record); break;
                    default: xml = Wrap(op.Name.LocalName, Error(op.Name.LocalName, "ErrorInvalidRequest", "not handled by the fake")); break;
                }
                return Task.FromResult(Xml(xml));
            }
        }

        // ---- folders ----------------------------------------------------------------------------

        sealed class Ref { public string Key; public FakeEwsFolder Folder; public string Error; }

        /// <summary>The folder a FolderId or a DistinguishedFolderId names: the mailbox key and the folder, or the error code.</summary>
        Ref Resolve(XElement id, string anchor, string impersonated)
        {
            if (id.Name == T + "FolderId")
            {
                string wanted = (string)id.Attribute("Id");
                foreach (var kv in _folders)
                {
                    FakeEwsFolder f = kv.Value.FirstOrDefault(x => x.Id == wanted);
                    if (f != null) return new Ref { Key = kv.Key, Folder = f };
                }
                return new Ref { Error = "ErrorFolderNotFound" };
            }
            string name = (string)id.Attribute("Id");
            string address = (string)id.Descendants(T + "EmailAddress").FirstOrDefault() ?? impersonated ?? anchor;
            bool archive = name.StartsWith("archive", StringComparison.OrdinalIgnoreCase);
            string key = archive ? address + "#archive" : address;
            if (!_folders.ContainsKey(key)) return new Ref { Error = archive ? "ErrorFolderNotFound" : "ErrorNonExistentMailbox" };
            string bare = archive ? name.Substring("archive".Length) : name;
            FakeEwsFolder found = null;
            if (bare.Equals("msgfolderroot", StringComparison.OrdinalIgnoreCase)) found = _folders[key].First(x => x.Id.StartsWith("ROOT:"));
            else if (bare.Equals("recoverableitemsroot", StringComparison.OrdinalIgnoreCase)) found = _folders[key].First(x => x.Id.StartsWith("RECOVERABLE:"));
            else found = _folders[key].FirstOrDefault(x => string.Equals(x.WellKnown, bare, StringComparison.OrdinalIgnoreCase));
            return found == null ? new Ref { Error = "ErrorFolderNotFound" } : new Ref { Key = key, Folder = found };
        }

        string FolderXml(string key, FakeEwsFolder f)
        {
            string element = f.Class == "IPF.Appointment" ? "CalendarFolder" : f.Class == "IPF.Contact" ? "ContactsFolder" : f.Class == "IPF.Task" ? "TasksFolder" : "Folder";
            long size = _items[key].Where(i => i.FolderId == f.Id).Sum(i => (long)(i.Data == null ? 0 : i.Data.Length));
            int children = _folders[key].Count(x => x.ParentId == f.Id);
            int count = _items[key].Count(i => i.FolderId == f.Id);
            return "<t:" + element + "><t:FolderId Id=\"" + f.Id + "\" ChangeKey=\"fk\"/><t:ParentFolderId Id=\"" + f.ParentId + "\" ChangeKey=\"fk\"/><t:FolderClass>" + f.Class + "</t:FolderClass><t:DisplayName>"
                + System.Security.SecurityElement.Escape(f.Name) + "</t:DisplayName><t:TotalCount>" + count + "</t:TotalCount><t:ChildFolderCount>" + children + "</t:ChildFolderCount>"
                + "<t:ExtendedProperty><t:ExtendedFieldURI PropertyTag=\"0xe08\" PropertyType=\"Long\"/><t:Value>" + size + "</t:Value></t:ExtendedProperty></t:" + element + ">";
        }

        string FindFolder(XElement op, string anchor, string impersonated, FakeEwsRequest record)
        {
            Ref parent = Resolve(op.Element(M + "ParentFolderIds").Elements().First(), anchor, impersonated);
            record.Folder = parent.Folder == null ? null : parent.Folder.Id;
            if (parent.Error != null) return Wrap("FindFolder", Error("FindFolder", parent.Error, parent.Error));
            bool deep = (string)op.Attribute("Traversal") == "Deep";
            var all = new List<FakeEwsFolder>();
            var level = new List<string> { parent.Folder.Id };
            while (level.Count > 0)
            {
                var next = new List<string>();
                foreach (string pid in level)
                    foreach (FakeEwsFolder c in _folders[parent.Key].Where(x => x.ParentId == pid)) { all.Add(c); next.Add(c.Id); }
                level = deep ? next : new List<string>();
            }
            XElement view = op.Element(M + "IndexedPageFolderView");
            int offset = view == null ? 0 : int.Parse((string)view.Attribute("Offset"));
            int max = Math.Min(PageSize, view == null ? int.MaxValue : int.Parse((string)view.Attribute("MaxEntriesReturned")));
            List<FakeEwsFolder> page = all.Skip(offset).Take(max).ToList();
            bool last = offset + page.Count >= all.Count;
            string folders = string.Concat(page.Select(f => FolderXml(parent.Key, f)));
            return Wrap("FindFolder", Success("FindFolder", "<m:RootFolder IndexedPagingOffset=\"" + (offset + page.Count) + "\" TotalItemsInView=\"" + all.Count + "\" IncludesLastItemInRange=\"" + (last ? "true" : "false") + "\"><t:Folders>" + folders + "</t:Folders></m:RootFolder>"));
        }

        string GetFolder(XElement op, string anchor, string impersonated, FakeEwsRequest record)
        {
            var messages = new StringBuilder();
            foreach (XElement id in op.Element(M + "FolderIds").Elements())
            {
                Ref r = Resolve(id, anchor, impersonated);
                record.Folder = (string)id.Attribute("Id");
                messages.Append(r.Error != null ? Error("GetFolder", r.Error, r.Error) : Success("GetFolder", "<m:Folders>" + FolderXml(r.Key, r.Folder) + "</m:Folders>"));
            }
            return Wrap("GetFolder", messages.ToString());
        }

        string CreateFolder(XElement op, string anchor, string impersonated, FakeEwsRequest record)
        {
            Ref parent = Resolve(op.Element(M + "ParentFolderId").Elements().First(), anchor, impersonated);
            if (parent.Error != null) return Wrap("CreateFolder", Error("CreateFolder", parent.Error, parent.Error));
            XElement folder = op.Element(M + "Folders").Elements().First();
            string name = (string)folder.Element(T + "DisplayName");
            string cls = folder.Name.LocalName == "CalendarFolder" ? "IPF.Appointment" : folder.Name.LocalName == "ContactsFolder" ? "IPF.Contact" : folder.Name.LocalName == "TasksFolder" ? "IPF.Task" : ((string)folder.Element(T + "FolderClass") ?? "IPF.Note");
            if (_folders[parent.Key].Any(x => x.ParentId == parent.Folder.Id && string.Equals(x.Name, name, StringComparison.OrdinalIgnoreCase)))
                return Wrap("CreateFolder", Error("CreateFolder", "ErrorFolderExists", "A folder with that name already exists."));
            FakeEwsFolder created = AddFolder(parent.Key, "FOLDER:" + parent.Key + ":" + (++_created), name, parent.Folder.Id, cls);
            return Wrap("CreateFolder", Success("CreateFolder", "<m:Folders><t:Folder><t:FolderId Id=\"" + created.Id + "\" ChangeKey=\"fk\"/></t:Folder></m:Folders>"));
        }

        // ---- items ------------------------------------------------------------------------------

        string ItemXml(FakeEwsItem i, bool details)
        {
            var sb = new StringBuilder();
            sb.Append("<t:Message><t:ItemId Id=\"" + System.Security.SecurityElement.Escape(i.Id) + "\" ChangeKey=\"" + i.ChangeKey + "\"/><t:ItemClass>" + i.Class + "</t:ItemClass><t:Subject>" + System.Security.SecurityElement.Escape(i.Subject) + "</t:Subject>");
            sb.Append("<t:Sensitivity>Normal</t:Sensitivity>");
            if (details) sb.Append("<t:Body BodyType=\"Text\">" + System.Security.SecurityElement.Escape(i.Body) + "</t:Body>");
            sb.Append("<t:Size>" + (i.Data == null ? 0 : i.Data.Length) + "</t:Size>");
            if (details && i.Attachments.Count > 0)
                sb.Append("<t:Attachments>" + string.Concat(i.Attachments.Select((a, n) => "<t:FileAttachment><t:AttachmentId Id=\"A" + n + "\"/><t:Name>" + System.Security.SecurityElement.Escape(a.Item1) + "</t:Name><t:ContentType>application/octet-stream</t:ContentType><t:Size>" + a.Item2 + "</t:Size><t:IsInline>false</t:IsInline></t:FileAttachment>")) + "</t:Attachments>");
            if (i.ReceivedUtc.HasValue) sb.Append("<t:DateTimeReceived>" + Iso(i.ReceivedUtc.Value) + "</t:DateTimeReceived>");
            sb.Append("<t:DateTimeSent>" + Iso((i.ReceivedUtc ?? i.CreatedUtc).AddSeconds(-5)) + "</t:DateTimeSent><t:DateTimeCreated>" + Iso(i.CreatedUtc) + "</t:DateTimeCreated>");
            sb.Append("<t:Importance>Normal</t:Importance><t:HasAttachments>" + (i.Attachments.Count > 0 ? "true" : "false") + "</t:HasAttachments>");
            if (details) sb.Append("<t:Preview>" + System.Security.SecurityElement.Escape(i.Body.Length > 40 ? i.Body.Substring(0, 40) : i.Body) + "</t:Preview>");
            sb.Append("<t:DisplayTo>" + System.Security.SecurityElement.Escape(string.Join("; ", i.To.Select(x => x.Split('<')[0].Trim()))) + "</t:DisplayTo><t:DisplayCc></t:DisplayCc>");
            if (details && i.To.Count > 0)
                sb.Append("<t:ToRecipients>" + string.Concat(i.To.Select(x => "<t:Mailbox><t:Name>" + System.Security.SecurityElement.Escape(x.Split('<')[0].Trim()) + "</t:Name><t:EmailAddress>" + (x.Contains("<") ? x.Substring(x.IndexOf('<') + 1).TrimEnd('>') : x) + "</t:EmailAddress></t:Mailbox>")) + "</t:ToRecipients>");
            if (i.FromAddress != null) sb.Append("<t:From><t:Mailbox><t:Name>" + System.Security.SecurityElement.Escape(i.FromName ?? i.FromAddress) + "</t:Name><t:EmailAddress>" + i.FromAddress + "</t:EmailAddress></t:Mailbox></t:From>");
            sb.Append("<t:IsRead>true</t:IsRead>");
            sb.Append("<t:LastModifiedTime>" + Iso(i.CreatedUtc) + "</t:LastModifiedTime></t:Message>");
            return sb.ToString();
        }

        string FindItem(XElement op, string anchor, string impersonated, FakeEwsRequest record)
        {
            Ref parent = Resolve(op.Element(M + "ParentFolderIds").Elements().First(), anchor, impersonated);
            record.Folder = parent.Folder == null ? null : parent.Folder.Id;
            if (parent.Error != null) return Wrap("FindItem", Error("FindItem", parent.Error, parent.Error));
            IEnumerable<FakeEwsItem> all = _items[parent.Key].Where(i => i.FolderId == parent.Folder.Id);
            XElement order = op.Element(M + "SortOrder");
            if (order != null)
            {
                XElement fo = order.Elements(T + "FieldOrder").First();
                string field = (string)fo.Element(T + "FieldURI").Attribute("FieldURI");
                bool descending = (string)fo.Attribute("Order") == "Descending";
                Func<FakeEwsItem, object> key = i => field == "item:Subject" ? (object)i.Subject : (i.ReceivedUtc ?? i.CreatedUtc);
                all = descending ? all.OrderByDescending(key) : all.OrderBy(key);
            }
            List<FakeEwsItem> list = all.ToList();
            XElement view = op.Element(M + "IndexedPageItemView");
            int offset = view == null ? 0 : int.Parse((string)view.Attribute("Offset"));
            int max = Math.Min(PageSize, view == null ? int.MaxValue : int.Parse((string)view.Attribute("MaxEntriesReturned")));
            List<FakeEwsItem> page = list.Skip(offset).Take(max).ToList();
            bool last = offset + page.Count >= list.Count;
            return Wrap("FindItem", Success("FindItem", "<m:RootFolder IndexedPagingOffset=\"" + (offset + page.Count) + "\" TotalItemsInView=\"" + list.Count + "\" IncludesLastItemInRange=\"" + (last ? "true" : "false") + "\"><t:Items>" + string.Concat(page.Select(i => ItemXml(i, false))) + "</t:Items></m:RootFolder>"));
        }

        FakeEwsItem Find(string id) { return _items.Values.SelectMany(x => x).FirstOrDefault(i => i.Id == id); }

        string GetItem(XElement op, string anchor)
        {
            var messages = new StringBuilder();
            bool mime = string.Equals((string)op.Descendants(T + "IncludeMimeContent").FirstOrDefault(), "true", StringComparison.OrdinalIgnoreCase);
            foreach (XElement id in op.Element(M + "ItemIds").Elements())
            {
                FakeEwsItem i = Find((string)id.Attribute("Id"));
                if (i == null) { messages.Append(Error("GetItem", "ErrorItemNotFound", "The specified object was not found in the store.")); continue; }
                string xml = ItemXml(i, true);
                if (mime) xml = xml.Replace("</t:Message>", "<t:MimeContent CharacterSet=\"UTF-8\">" + Convert.ToBase64String(Encoding.UTF8.GetBytes(i.Mime ?? ("Subject: " + i.Subject + "\r\n\r\n" + i.Body))) + "</t:MimeContent></t:Message>");
                messages.Append(Success("GetItem", "<m:Items>" + xml + "</m:Items>"));
            }
            return Wrap("GetItem", messages.ToString());
        }

        string ExportItems(XElement op)
        {
            var messages = new StringBuilder();
            foreach (XElement id in op.Element(M + "ItemIds").Elements())
            {
                string wanted = (string)id.Attribute("Id");
                FakeEwsItem i = FailExport.Contains(wanted) ? null : Find(wanted);
                if (i == null) { messages.Append("<m:ExportItemsResponseMessage ResponseClass=\"Error\"><m:MessageText>The specified object was not found in the store.</m:MessageText><m:ResponseCode>ErrorItemNotFound</m:ResponseCode></m:ExportItemsResponseMessage>"); continue; }
                messages.Append("<m:ExportItemsResponseMessage ResponseClass=\"Success\"><m:ResponseCode>NoError</m:ResponseCode><m:ItemId Id=\"" + System.Security.SecurityElement.Escape(i.Id) + "\" ChangeKey=\"CQAAAA==\"/><m:Data>" + (CorruptExport.Contains(wanted) ? "AAAA*AAA" : Convert.ToBase64String(i.Data ?? new byte[0], LineBreaks ? Base64FormattingOptions.InsertLineBreaks : Base64FormattingOptions.None)) + "</m:Data></m:ExportItemsResponseMessage>");
            }
            return Wrap("ExportItems", messages.ToString());
        }

        string UploadItems(XElement op)
        {
            XElement item = op.Descendants(T + "Item").First();
            if (UploadError != null) return Wrap("UploadItems", Error("UploadItems", UploadError, UploadError));
            string folderId = (string)item.Element(T + "ParentFolderId").Attribute("Id");
            string key = _folders.Where(kv => kv.Value.Any(f => f.Id == folderId)).Select(kv => kv.Key).FirstOrDefault();
            if (key == null) return Wrap("UploadItems", Error("UploadItems", "ErrorFolderNotFound", "The folder does not exist."));
            byte[] data = Convert.FromBase64String((string)item.Element(T + "Data"));
            var created = new FakeEwsItem { Id = "ITEM:" + key + ":" + (++_created), FolderId = folderId, Data = data, CreatedUtc = DateTime.UtcNow, ReceivedUtc = DateTime.UtcNow };
            _items[key].Add(created);
            return Wrap("UploadItems", Success("UploadItems", "<m:ItemId Id=\"" + created.Id + "\" ChangeKey=\"" + created.ChangeKey + "\"/>"));
        }
    }
}
