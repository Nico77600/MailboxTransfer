// =============================================================================
//  Mailbox Transfer - engine: what each PST has already given to a mailbox
// -----------------------------------------------------------------------------
//  One folder per mailbox, two files per PST, named by the key Outlook gives a PST when it creates it (a copy or another file name keeps that key):
//    <key>.json   the last import of the PST into this mailbox: state (running, partial, complete), file, choice of folders, job, computer, dates, counts
//    <key>.keys   16 bytes for each message of the PST that is in the mailbox (MessageKey)
//  The register folder may be a share: several computers import into the same mailbox one after the other. The job that imports a PST keeps its .keys file open
//  for writing until it ends (or dies), so a second job leaves that PST alone meanwhile.
//
//  PstMessageLedger answers, for each message of a PST, the question of the import: send it, or is it there already?
// =============================================================================
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;

namespace MailboxTransfer
{
    /// <summary>
    /// What makes a message the same one in two PST files: class, subject, dates, attachments and its message id. An item without message id (a contact, a task, a draft) is known by its
    /// search key and its last change. Not the folder, the read state, the flags nor the categories. Null when the message has neither: such a message is never taken for another one.
    /// </summary>
    public static class MessageKey
    {
        public const int Size = 16;

        public static Guid? Of(FxMessage m)
        {
            bool byMessageId = !string.IsNullOrWhiteSpace(m.GetString(0x1035));
            if (!byMessageId && Value(m, 0x300B) == null) return null;
            using (var h = IncrementalHash.CreateHash(HashAlgorithmName.SHA256))
            {
                Action<string> add = s => h.AppendData(Encoding.UTF8.GetBytes((s ?? "") + "\n"));
                add(m.GetString(0x001A)); add(m.GetString(0x0037)); add(Value(m, 0x0039)); add(Value(m, 0x0E06));
                if (byMessageId) add(m.GetString(0x1035).Trim());
                else { add(Value(m, 0x300B)); add(Value(m, 0x3008)); }
                foreach (FxAttachment a in m.Attachments)
                {
                    FxProperty data = a.Properties.FirstOrDefault(p => p.Id == 0x3701 && !p.IsNamed);
                    add(a.Embedded != null ? "message" : data == null ? "none" : data.RawLength.ToString(CultureInfo.InvariantCulture));
                }
                return new Guid(new ReadOnlySpan<byte>(h.GetHashAndReset(), 0, Size));
            }
        }

        static string Value(FxMessage m, ushort id)
        {
            FxProperty p = m.Find(id);
            return p == null || p.IsLazy || p.Raw == null || p.Raw.Length == 0 ? null : Convert.ToBase64String(p.Raw);
        }
    }

    public sealed class PstRegisterEntry
    {
        public string State { get; set; }
        public string SourcePath { get; set; }
        /// <summary>Length and start of the file: the same ones mean that the file has not changed, whatever its name.</summary>
        public string Content { get; set; }
        public string Choice { get; set; }
        public string TargetFolder { get; set; }
        public string Job { get; set; }
        public string Computer { get; set; }
        public DateTime UpdatedUtc { get; set; }
        public long Done { get; set; }
        public long Refused { get; set; }
        public long Present { get; set; }

        /// <summary>The whole file, as it is now, was imported with the same choice of folders, and nothing was refused.</summary>
        public bool IsWhole(string content, string choice) { return State == PstRegister.Complete && Refused == 0 && Content == content && Choice == choice; }

        public string Where() { return "computer " + Computer + ", job '" + Job + "', " + UpdatedUtc.ToString("yyyy-MM-dd HH:mm", CultureInfo.InvariantCulture) + " UTC, folder '" + TargetFolder + "'"; }
    }

    public sealed class PstRegister
    {
        public const string Running = "running", Partial = "partial", Complete = "complete";
        readonly string _folder;

        /// <summary>Writes nothing.</summary>
        public PstRegister(string root, string mailboxId)
        {
            string id = mailboxId.StartsWith("MBX:", StringComparison.OrdinalIgnoreCase) ? mailboxId.Substring(4).Split('@')[0] : mailboxId;
            _folder = Path.Combine(root, FileNaming.SafeFileName(id.ToLowerInvariant()));
        }

        /// <summary>The register an import uses, null when it has none.</summary>
        public static PstRegister For(PstImportOptions o) { return string.IsNullOrEmpty(o.RegisterPath) ? null : new PstRegister(o.RegisterPath, o.TargetMailboxId); }

        /// <summary>The key of a PST: the record key of its store; the length and the start of the file when the store cannot be read.</summary>
        public static string KeyOf(string path)
        {
            byte[] key = null;
            try { using (PstReader r = PstReader.Open(path)) key = r.RecordKey; }
            catch (Exception ex) when (ex is PstFormatException || ex is IOException || ex is UnauthorizedAccessException) { }
            return key != null && key.Length == 16 && key.Any(b => b != 0) ? Convert.ToHexString(key).ToLowerInvariant() : "file-" + PstImportFiles.ContentOf(path).Replace('|', '-');
        }

        string PathOf(string pstKey, string extension) { return Path.Combine(_folder, pstKey + extension); }

        public PstRegisterEntry Read(string pstKey)
        {
            string path = PathOf(pstKey, ".json");
            try { return File.Exists(path) ? JsonSerializer.Deserialize<PstRegisterEntry>(File.ReadAllText(path)) : null; }
            catch (Exception ex) when (ex is JsonException || ex is IOException) { return null; }
        }

        public List<Guid> Keys(string pstKey)
        {
            string path = PathOf(pstKey, ".keys");
            if (!File.Exists(path)) return new List<Guid>();
            using (var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite, 1 << 16, FileOptions.SequentialScan)) return ReadKeys(fs);
        }

        internal static List<Guid> ReadKeys(Stream s)
        {
            var list = new List<Guid>();
            var b = new byte[MessageKey.Size];
            while (s.ReadAtLeast(b, b.Length, false) == b.Length) list.Add(new Guid(b));
            return list;
        }

        /// <summary>The keys of the PST files this mailbox received something from.</summary>
        public List<string> PstKeys()
        {
            return Directory.Exists(_folder) ? Directory.EnumerateFiles(_folder, "*.keys").Select(Path.GetFileNameWithoutExtension).ToList() : new List<string>();
        }

        /// <summary>The job that is importing this PST into the same mailbox now, null when there is none.</summary>
        public string Holder(string pstKey)
        {
            string path = PathOf(pstKey, ".keys");
            if (!File.Exists(path)) return null;
            try { using (new FileStream(path, FileMode.Open, FileAccess.Write, FileShare.ReadWrite)) return null; }
            catch (UnauthorizedAccessException) { return null; }
            catch (IOException ex) when (PstFileAccess.IsInUse(ex)) { PstRegisterEntry entry = Read(pstKey); return entry == null ? "another job" : entry.Where(); }
        }

        /// <summary>Takes a PST for this job. Null when another job is importing it into the same mailbox.</summary>
        public PstRegisterWriter Take(string pstKey)
        {
            try
            {
                Directory.CreateDirectory(_folder);
                return new PstRegisterWriter(PathOf(pstKey, ".keys"), PathOf(pstKey, ".json"));
            }
            catch (IOException ex) when (PstFileAccess.IsInUse(ex)) { return null; }
            catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException)
            {
                throw new InvalidOperationException("The register of the imported PST files cannot be written in " + _folder + ": " + ex.Message + " Nothing was sent. Give another folder with -RegisterPath.", ex);
            }
        }
    }

    /// <summary>The two files of one PST in the register, held by the job that imports it.</summary>
    public sealed class PstRegisterWriter : IDisposable
    {
        readonly FileStream _keys;
        readonly string _entryPath;
        readonly object _l = new object();
        /// <summary>Why the register could not be written (the share went away, for instance). What is missing is written by the next run of the job.</summary>
        public string Error { get; private set; }

        internal PstRegisterWriter(string keysPath, string entryPath)
        {
            _entryPath = entryPath;
            _keys = new FileStream(keysPath, FileMode.OpenOrCreate, FileAccess.ReadWrite, FileShare.Read, 1);
        }

        public List<Guid> Keys()
        {
            lock (_l)
            {
                _keys.Position = 0;
                List<Guid> keys = PstRegister.ReadKeys(_keys);
                _keys.SetLength((long)keys.Count * MessageKey.Size);   // an entry cut by a power failure
                _keys.Position = _keys.Length;
                return keys;
            }
        }

        public void Add(IEnumerable<Guid> keys)
        {
            var b = keys.SelectMany(k => k.ToByteArray()).ToArray();
            lock (_l) Try(() => _keys.Write(b, 0, b.Length));
        }

        public void Save(PstRegisterEntry entry)
        {
            lock (_l)
                Try(() =>
                {
                    File.WriteAllText(_entryPath + ".new", JsonSerializer.Serialize(entry, new JsonSerializerOptions { WriteIndented = true }));
                    File.Move(_entryPath + ".new", _entryPath, true);
                });
        }

        void Try(Action write)
        {
            if (Error != null) return;
            try { write(); }
            catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException) { Error = ex.Message; }
        }

        public void Dispose() { lock (_l) _keys.Dispose(); }
    }

    /// <summary>What to do with a message of a PST: send it; nothing, a message of this PST that is in the mailbox already; or it is also in another PST that was or is being imported.</summary>
    public enum PstMessagePlace { New, Present, InAnotherPst }

    /// <summary>
    /// Counts, for each PST and each message key, the copies that are in the mailbox or on their way, and tells for each message of a file whether one of them is this message.
    /// A PST that holds the same message twice gives two copies; an older or newer version of the PST gives none again.
    /// </summary>
    public sealed class PstMessageLedger
    {
        readonly Dictionary<string, Dictionary<Guid, int>> _copies = new Dictionary<string, Dictionary<Guid, int>>();
        readonly Dictionary<Guid, int> _owner = new Dictionary<Guid, int>();
        readonly List<string> _pstKeys = new List<string>();
        const int Several = -1;
        Dictionary<Guid, int> _seen;
        string _current;

        static void Count(Dictionary<Guid, int> d, Guid key, int n) { int was; d.TryGetValue(key, out was); d[key] = was + n; }

        Dictionary<Guid, int> CopiesOf(string pstKey)
        {
            Dictionary<Guid, int> d;
            if (!_copies.TryGetValue(pstKey, out d)) _copies[pstKey] = d = new Dictionary<Guid, int>();
            return d;
        }

        int IndexOf(string pstKey)
        {
            int i = _pstKeys.IndexOf(pstKey);
            if (i < 0) { i = _pstKeys.Count; _pstKeys.Add(pstKey); }
            return i;
        }

        void Own(int index, Guid key)
        {
            int was;
            _owner[key] = !_owner.TryGetValue(key, out was) || was == index ? index : Several;
        }

        /// <summary>Copies of messages of this PST that are in the mailbox or on their way.</summary>
        public void Add(string pstKey, IEnumerable<Guid> keys)
        {
            Dictionary<Guid, int> d = CopiesOf(pstKey);
            int index = IndexOf(pstKey);
            foreach (Guid k in keys) { Count(d, k, 1); Own(index, k); }
        }

        /// <summary>Begins a file. <paramref name="listed"/>: its messages an earlier run listed already, each one stands for a copy.</summary>
        public void Begin(string pstKey, IEnumerable<Guid> listed)
        {
            _current = pstKey;
            _seen = new Dictionary<Guid, int>();
            foreach (Guid k in listed) Count(_seen, k, 1);
        }

        /// <summary>A message of the file that the journal knows already.</summary>
        public void Known(Guid key) { Count(_seen, key, 1); }

        /// <summary>The next message of the file. A message to send is counted as a copy at once, unless <paramref name="skipOthers"/> leaves out the messages of other PST files.</summary>
        public PstMessagePlace Next(Guid key, bool skipOthers)
        {
            Dictionary<Guid, int> d = CopiesOf(_current);
            int copies, seen, owner, index = IndexOf(_current);
            d.TryGetValue(key, out copies); _seen.TryGetValue(key, out seen);
            if (copies > seen) { _seen[key] = seen + 1; return PstMessagePlace.Present; }
            bool elsewhere = _owner.TryGetValue(key, out owner) && owner != index;
            if (elsewhere && skipOthers) return PstMessagePlace.InAnotherPst;
            d[key] = copies + 1; _seen[key] = seen + 1;
            Own(index, key);
            return elsewhere ? PstMessagePlace.InAnotherPst : PstMessagePlace.New;
        }
    }
}
