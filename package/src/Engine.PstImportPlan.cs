// =============================================================================
//  Mailbox Transfer - engine: import from PST - sources, folder plan and scan
// -----------------------------------------------------------------------------
//  PstImportFiles       the PST files of an import: files and folders, split parts (name.pst, name-0002.pst, ...) in order
//  PstImportPrepare     integrity check of each file with our checker; a damaged file is refused unless a repair is asked for
//                       (then it is repaired into a temporary copy with PstRepair and the import reads that copy)
//  PstImportWellKnown         which folders of the PST are the Inbox, Sent Items, Deleted Items, ... (store entry ids, then names)
//  PstImportPlanner     the folders of the PST mapped to folders of the target, the items and their size, the estimated duration
//  PstImportScanner     the messages of a folder: class, subject, size of the FastTransfer stream and a fingerprint (journal key)
//
//  The engine never writes to the console: long operations take a CancellationToken and an IProgress<PstProgress>.
// =============================================================================
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;

namespace MailboxTransfer
{
    public sealed class PstImportOptions
    {
        /// <summary>PST files and/or folders holding PST files (split parts are taken in order).</summary>
        public List<string> PstPaths = new List<string>();
        public string TargetMailboxId;
        /// <summary>Path in the target below which the folder tree of the PST is recreated ("Imported/2019"). Required unless MergeWellKnown covers everything.</summary>
        public string TargetFolder;
        /// <summary>PST path prefix (below the top folder of the PST) -> target path prefix (below TargetFolder). The longest prefix wins.</summary>
        public IDictionary<string, string> FolderMap;
        /// <summary>The well-known folders of the PST (Inbox, Sent Items, ...) are imported into the matching folders of the mailbox. Default: they are subfolders of TargetFolder like any other.</summary>
        public bool MergeWellKnown;
        /// <summary>Each PST file gets its own subfolder (named after its store) below TargetFolder. Default: all files are one tree (the parts of a split PST).</summary>
        public bool PerFileSubfolder;
        /// <summary>Check each file with the integrity checker first (default). False: the items that cannot be read are refused one by one.</summary>
        public bool Check = true;
        /// <summary>A damaged file is repaired into a temporary copy (Level) and the import reads the copy; else a damaged file is left out.</summary>
        public bool Repair;
        public PstRepairLevel RepairLevel = PstRepairLevel.Rebuild;
        public bool KeepDamagedAttachments;
        /// <summary>Folder for the repaired copies. Null: next to the journal.</summary>
        public string WorkPath;
        public string JobName = "pstimport";
        public int Concurrency = TransferLimits.MaxConcurrency;
        public int MaxAttempts = 3;
        public bool AutoReconcile = true;
        public double ReconcileDelaySeconds = 300;
        public int ReconcileRounds = 3;
        /// <summary>The job waits once the target holds this many bytes (see <see cref="MailboxRoom"/>); 0: no limit.</summary>
        public long StopAtBytes;
        /// <summary>
        /// Rate of an import into one mailbox, for the estimated duration. Exchange Online takes 150 MB of upload per mailbox in 5 minutes, and an item is sent as base64:
        /// about 1.3 GiB of ordinary mail per hour. Very large items go faster (a request that begins below the limit is accepted whole).
        /// </summary>
        public double AssumedGiBPerHour = 1.3;
        /// <summary>Only the folders of the PST these patterns choose (paths below the top folder, see <see cref="FolderFilter"/>); empty: every folder.</summary>
        public List<string> IncludeFolders = new List<string>();
        /// <summary>The folders (and what is below them) these patterns choose are left out; an exclusion wins over an inclusion.</summary>
        public List<string> ExcludeFolders = new List<string>();
        /// <summary>The files as the plan checked them: the job does not check them again when they have not changed since.</summary>
        public List<PstImportSource> KnownSources;
        /// <summary>The folder of the register (<see cref="PstRegister"/>): what earlier jobs imported from each PST. Null: only this job is known.</summary>
        public string RegisterPath;
        /// <summary>The register does not hold anything back: a PST that was imported into this mailbox is imported once more.</summary>
        public bool ImportAgain;
        /// <summary>A message that is also in another PST imported into this mailbox is not sent (default: it is sent, and counted).</summary>
        public bool SkipDuplicates;
    }

    /// <summary>A PST file of the import, as it was checked.</summary>
    public sealed class PstImportSource
    {
        public string SourcePath;
        /// <summary>The repaired copy the import reads, or null when the source itself is read.</summary>
        public string WorkPath;
        /// <summary>Identity in the journal: file name and length (the same file again is the same source).</summary>
        public string PstId;
        public long Length, LastWriteTicks;
        public bool Checked, Repaired;
        public PstFileState State;
        public int CheckErrors, CheckWarnings;
        /// <summary>What was found or done (the first findings, the repair result).</summary>
        public string Note;
        /// <summary>In a plan: the file is damaged, and the import repairs it into a temporary copy.</summary>
        public bool WillRepair;
        /// <summary>The choice of folders (<see cref="PstImportPlanner.Choice"/>) an earlier run listed the items of the file with, null when they are not all in the journal.</summary>
        public string Listed;
        /// <summary>An earlier run of the job (or another job, see <see cref="ImportedBefore"/>) settled every item of the file, which has not changed since: it is not opened again.</summary>
        public bool Finished;
        /// <summary>The key of the PST in the register: a copy of the file, or the same file later, has the same one.</summary>
        public string PstKey;
        /// <summary>The import of the whole file by another job, as the register tells it; null when there was none.</summary>
        public string ImportedBefore;
        /// <summary>The job that is importing this PST into the same mailbox now, or null.</summary>
        public string HeldBy { get { return _heldBy; } set { _heldBy = value; if (value != null) State = PstFileState.InUse; } }
        string _heldBy;
        /// <summary>The repaired copy is not the one an earlier run listed: the messages may be at other places in it.</summary>
        public bool NewCopy;
        /// <summary>Why this run could not repair the file; the next run tries again.</summary>
        public string RepairError;
        /// <summary>The messages the repair of this run could not read, or not completely; null when this run did not repair the file.</summary>
        public List<PstImportItemReport> Losses;
        public string OpenPath { get { return WorkPath ?? SourcePath; } }
        public bool Damaged { get { return State == PstFileState.Damaged; } }
        /// <summary>The file is not imported (<see cref="Why"/>); the other files are.</summary>
        public bool LeftOut { get { return State != PstFileState.Clean && !Finished && (HeldBy != null || WorkPath == null && !WillRepair); } }
        /// <summary>Left out for now only: another program or another job holds the file.</summary>
        public bool InUse { get { return LeftOut && State == PstFileState.InUse; } }

        public string Why(bool repair)
        {
            if (HeldBy != null) return "is being imported into this mailbox by another job (" + HeldBy + "). Run the same command again once that job has ended.";
            switch (State)
            {
                case PstFileState.InUse: return "is open in another program (Outlook, for instance). Close it there, then run the same command again.";
                case PstFileState.OldFormat: return "has the old ANSI format (Outlook 97 to 2002), which this tool does not read. In Outlook, move its content into a new Outlook data file (.pst).";
                case PstFileState.Unreadable: return "cannot be read (" + Note + "). Check the file and your rights on it.";
                case PstFileState.Damaged:
                    return "is damaged (" + Note + "). " + (RepairError != null || repair ? "It could not be repaired: " + (RepairError ?? "no usable copy") : "Run again without -NoRepair to import from a repaired copy (the file itself is never modified).");
                default: return null;
            }
        }
    }

    public sealed class PstFolderPlan
    {
        public string PstId;
        public uint Nid;
        /// <summary>Path below the top folder of the PST ("" for the top folder itself).</summary>
        public string PstPath;
        public string TargetPath;
        public string ContainerClass;
        /// <summary>inbox, sentitems, deleteditems, drafts, outbox, junkemail, calendar, contacts, tasks, notes, journal, or null.</summary>
        public string WellKnown;
        public long Items, Bytes, Associated;
        public bool Exists;
        public string TargetFolderId;
        public string TargetMailbox;
    }

    public sealed class PstImportPlan
    {
        public List<PstImportSource> Sources = new List<PstImportSource>();
        public List<PstFolderPlan> Folders = new List<PstFolderPlan>();
        /// <summary>Target paths that do not exist yet (parents before children).</summary>
        public List<string> PathsToCreate = new List<string>();
        public int FoldersExisting;
        public long Items, Bytes, Associated, Unreadable;
        /// <summary>Items that are in the mailbox already (counted in Items too), and items that are also in another PST of this mailbox.</summary>
        public long Present, Duplicates;
        /// <summary>False: the items are the ones the folders announce and the size is the one of the files (no message was read).</summary>
        public bool Counted = true;
        public double EstimatedSeconds;
        /// <summary>Things the operator should know: folders left out, files that are damaged, ...</summary>
        public List<string> Notes = new List<string>();
        /// <summary>No file can be imported.</summary>
        public bool Blocked { get { return Sources.Count > 0 && Sources.All(s => s.LeftOut); } }
    }

    public sealed class PstScanItem
    {
        public uint Nid;
        public string Class, Subject;
        /// <summary>Length of the FastTransfer stream (without the envelope), 0 when the message could not be read.</summary>
        public long Size;
        public string Fingerprint;
        public Guid? Key;
        /// <summary>The message cannot be read (or expressed): why.</summary>
        public string Error;
    }

    public static class PstImportFiles
    {
        static readonly Regex Part = new Regex(@"^(?<base>.*?)(?:-(?<n>\d{2,6}))?$", RegexOptions.Compiled);

        /// <summary>
        /// The files of the split PST a file belongs to, in order: name.pst, name-002.pst, name-003.pst... (three or four digits), up to the first number that is missing.
        /// A file that is not part of one is alone in the list.
        /// </summary>
        public static List<string> PartsOf(string path)
        {
            string full = Path.GetFullPath(path), dir = Path.GetDirectoryName(full), stem = Path.GetFileNameWithoutExtension(full);
            Match m = Regex.Match(stem, @"^(?<base>.+)-\d{3,4}$");
            if (m.Success && File.Exists(Path.Combine(dir, m.Groups["base"].Value + ".pst"))) stem = m.Groups["base"].Value;
            var parts = new List<string> { Path.Combine(dir, stem + ".pst") };
            string digits = File.Exists(PartName(dir, stem, 2, "D3")) ? "D3" : "D4";
            for (int n = 2; File.Exists(PartName(dir, stem, n, digits)); n++) parts.Add(PartName(dir, stem, n, digits));
            return parts.Contains(full, StringComparer.OrdinalIgnoreCase) ? parts : new List<string> { full };
        }

        static string PartName(string dir, string stem, int n, string digits) { return Path.Combine(dir, stem + "-" + n.ToString(digits) + ".pst"); }

        /// <summary>
        /// The files in import order: a folder gives its *.pst files (a split PST: name.pst, name-0002.pst, name-0003.pst, ...), a file stays where it was given.
        /// <paramref name="wholeSplit"/>: the first file of a split PST brings its other parts; a later part named by itself stays alone.
        /// </summary>
        public static List<string> Resolve(IEnumerable<string> paths, bool wholeSplit = false)
        {
            var list = new List<string>();
            foreach (string p in paths)
            {
                if (string.IsNullOrWhiteSpace(p)) continue;
                if (Directory.Exists(p))
                {
                    var files = Directory.GetFiles(p, "*.pst", SearchOption.TopDirectoryOnly).ToList();
                    if (files.Count == 0) throw new FileNotFoundException("No .pst file in the folder " + p);
                    files.Sort(CompareParts);
                    list.AddRange(files.Select(Path.GetFullPath));
                }
                else if (File.Exists(p))
                {
                    List<string> parts = wholeSplit ? PartsOf(p) : null;
                    if (parts != null && string.Equals(parts[0], Path.GetFullPath(p), StringComparison.OrdinalIgnoreCase)) list.AddRange(parts);
                    else list.Add(Path.GetFullPath(p));
                }
                else throw new FileNotFoundException("PST file or folder not found: " + p);
            }
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            return list.Where(seen.Add).ToList();
        }

        /// <summary>The PST files in the subfolders of the folders given: an import does not take them.</summary>
        public static int CountBelow(IEnumerable<string> paths)
        {
            var o = new EnumerationOptions { RecurseSubdirectories = true, AttributesToSkip = FileAttributes.ReparsePoint };
            int n = 0;
            foreach (string p in paths.Where(p => !string.IsNullOrWhiteSpace(p) && Directory.Exists(p)))
                n += Directory.EnumerateDirectories(p).Sum(d => Directory.EnumerateFiles(d, "*.pst", o).Count());
            return n;
        }

        static int CompareParts(string a, string b)
        {
            Match ma = Part.Match(Path.GetFileNameWithoutExtension(a)), mb = Part.Match(Path.GetFileNameWithoutExtension(b));
            int c = string.Compare(ma.Groups["base"].Value, mb.Groups["base"].Value, StringComparison.OrdinalIgnoreCase);
            if (c != 0) return c;
            int na = ma.Groups["n"].Success ? int.Parse(ma.Groups["n"].Value) : 0, nb = mb.Groups["n"].Success ? int.Parse(mb.Groups["n"].Value) : 0;
            return na.CompareTo(nb);
        }

        /// <summary>
        /// Identity of a PST file in the journal: name, length and a hash of its first megabyte (the header with its CRCs, the root B-tree references and
        /// the first blocks). Two different files with the same name and size do not collide; a file that was changed (by Outlook, for instance)
        /// gets another identity, which the job reports instead of importing it again silently.
        /// </summary>
        public static string IdOf(string path)
        {
            return LegacyIdOf(path) + "|" + ContentTag(path);
        }

        /// <summary>The same without the name.</summary>
        public static string ContentOf(string path) { return new FileInfo(path).Length + "|" + ContentTag(path); }

        /// <summary>The identity used before the content tag existed (name and length): a journal that knows it keeps it.</summary>
        public static string LegacyIdOf(string path)
        {
            var fi = new FileInfo(path);
            return fi.Name.ToLowerInvariant() + "|" + fi.Length;
        }

        const int TagBytes = 1024 * 1024;

        static string ContentTag(string path)
        {
            try
            {
                using (var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete, 4096))
                {
                    var buf = new byte[(int)Math.Min(fs.Length, TagBytes)];
                    int got = 0, n;
                    while (got < buf.Length && (n = fs.Read(buf, got, buf.Length - got)) > 0) got += n;
                    return BitConverter.ToString(SHA256.HashData(new ReadOnlySpan<byte>(buf, 0, got))).Replace("-", "").ToLowerInvariant().Substring(0, 16);
                }
            }
            catch (IOException) { return "unread"; }
            catch (UnauthorizedAccessException) { return "unread"; }
        }
    }

    public static class PstImportPrepare
    {
        /// <summary>
        /// Checks each file with our integrity checker (unless Check is off: then it is only opened). A file with errors is repaired into a temporary copy when the options ask for it
        /// (the copy stays until the file is finished: a second run reads the same copy, so the node ids stay the ones the journal knows), else it is left out.
        /// <paramref name="known"/> returns what an earlier run of the job recorded for a file (check result and repaired copy), so that a resumed run does not check again.
        /// <paramref name="repaired"/> is called as soon as a copy is ready: a run stopped after it does not repair the file again.
        /// </summary>
        public static List<PstImportSource> Run(PstImportOptions o, Func<string, PstImportSource> known, string defaultWorkPath, bool plan,
            IProgress<PstProgress> progress, CancellationToken ct, Action<PstImportSource> repaired = null)
        {
            var result = new List<PstImportSource>();
            string choice = PstImportPlanner.Choice(o);
            PstRegister register = PstRegister.For(o);
            foreach (string path in PstImportFiles.Resolve(o.PstPaths, true))
            {
                ct.ThrowIfCancellationRequested();
                var fi = new FileInfo(path);
                var s = new PstImportSource { SourcePath = path, PstId = PstImportFiles.IdOf(path), Length = fi.Length, LastWriteTicks = fi.LastWriteTimeUtc.Ticks };
                PstImportSource before = known == null ? null : known(s.PstId);
                if (before == null && known != null)
                {
                    // a journal written before the content tag knows the file by name and length: keep that key, so that the job goes on
                    string legacy = PstImportFiles.LegacyIdOf(path);
                    PstImportSource old = known(legacy);
                    if (old != null) { s.PstId = legacy; before = old; }
                }
                if (before != null && before.LastWriteTicks != s.LastWriteTicks) before = null;
                if (before != null) { s.Listed = before.Listed; s.Finished = before.Finished && before.Listed == choice; if (before.State == PstFileState.Clean || before.Damaged) s.PstKey = before.PstKey; }
                if (s.PstKey == null) s.PstKey = PstRegister.KeyOf(path);
                if (register != null && !s.Finished)
                {
                    PstRegisterEntry entry = register.Read(s.PstKey);
                    if (s.Listed == null && !o.ImportAgain && entry != null && entry.IsWhole(PstImportFiles.ContentOf(path), choice)) { s.Finished = true; s.ImportedBefore = entry.Where(); }
                    else s.HeldBy = register.Holder(s.PstKey);
                    if (s.Finished || s.HeldBy != null) { result.Add(s); continue; }
                }
                if (before != null && (s.Finished || before.Checked && (before.State == PstFileState.Clean || before.State == PstFileState.Damaged) && (!before.Repaired || before.WorkPath != null && File.Exists(before.WorkPath))))
                {
                    s.Checked = before.Checked; s.State = before.State; s.CheckErrors = before.CheckErrors; s.CheckWarnings = before.CheckWarnings; s.Note = before.Note;
                    s.Repaired = before.Repaired; s.WorkPath = before.WorkPath;
                    if (s.Finished) { result.Add(s); continue; }
                    string why;
                    PstFileState now = PstFileAccess.Probe(s.OpenPath, out why);
                    if (s.State == PstFileState.Clean && now != PstFileState.Clean) { s.State = now; s.Note = why; }
                }
                else
                {
                    if (before != null && before.Repaired) { s.Listed = null; s.NewCopy = true; }
                    Examine(o, s, progress, ct);
                }
                if (s.Damaged && s.WorkPath == null && o.Repair)
                {
                    if (plan) s.WillRepair = true;
                    else
                    {
                        Repair(o, s, defaultWorkPath, progress, ct);
                        if (s.Repaired && repaired != null) repaired(s);
                    }
                }
                result.Add(s);
            }
            return result;
        }

        static void Examine(PstImportOptions o, PstImportSource s, IProgress<PstProgress> progress, CancellationToken ct)
        {
            if (!o.Check) { s.State = PstFileAccess.Probe(s.SourcePath, out s.Note); return; }
            PstCheckReport rep = PstChecker.Check(s.SourcePath, new PstCheckOptions { MaxPerCode = 5, Cancellation = ct, ProgressReport = progress });
            ct.ThrowIfCancellationRequested();
            s.Checked = true; s.State = rep.State; s.CheckErrors = rep.Errors; s.CheckWarnings = rep.Warnings;
            s.Note = rep.InShort();
        }

        /// <summary>What the repair lost of the messages an import takes: the ones below the top folder of the PST, and the ones whose folder is lost.</summary>
        static List<PstImportItemReport> Losses(PstRepairReport r, string copy)
        {
            string top;
            using (PstReader reader = PstReader.Open(copy)) { PstReaderFolder f = PstImportPlanner.TopFolder(reader); top = f == null ? "/" : "/" + PstImportPlanner.Clean(f.Name) + "/"; }
            var losses = new List<PstImportItemReport>();
            foreach (PstRepairItem i in r.Items)
            {
                if (i.Status == PstItemStatus.Recovered || PstFormat.NidType(i.SourceNid) == PstFormat.NtAssocMessage) continue;
                string folder = i.SourceFolder + "/";
                bool known = folder.StartsWith(top, StringComparison.Ordinal);
                if (!known && !HasNoFolder(i.SourceFolder)) continue;
                losses.Add(new PstImportItemReport
                {
                    Pst = r.SourcePath, State = i.Status.ToString(), Folder = known ? folder.Substring(top.Length).TrimEnd('/') : i.SourceFolder, Subject = i.Subject, Nid = i.SourceNid, Reason = string.Join("; ", i.Lost)
                });
            }
            return losses;
        }

        /// <summary>The folder of the message is not known: the names <see cref="PstRepair"/> gives then.</summary>
        internal static bool HasNoFolder(string folder)
        {
            return folder == "(no folder)" || folder.StartsWith("(folder 0x", StringComparison.Ordinal) || folder.StartsWith("(detached)", StringComparison.Ordinal);
        }

        internal static string CopyFolder(PstImportOptions o, string defaultWorkPath)
        {
            string dir = o.WorkPath ?? defaultWorkPath;
            return string.IsNullOrEmpty(dir) ? Path.Combine(Path.GetTempPath(), "mbt-pstimport") : dir;
        }

        static void Repair(PstImportOptions o, PstImportSource s, string defaultWorkPath, IProgress<PstProgress> progress, CancellationToken ct)
        {
            string dir = CopyFolder(o, defaultWorkPath);
            Directory.CreateDirectory(dir);
            string target = Path.Combine(dir, Path.GetFileNameWithoutExtension(s.SourcePath) + "-" + s.Length + ".repaired.pst");
            var ro = new PstRepairOptions { Level = o.RepairLevel, Overwrite = true, KeepDamagedAttachments = o.KeepDamagedAttachments, CheckBefore = false, CheckAfter = true };
            PstRepairReport r = PstRepair.Repair(s.SourcePath, target, ro, progress, ct);
            bool empty = r.Success && r.Used == PstRepairLevel.Salvage && r.ItemsRecovered + r.ItemsPartial == 0;
            if (!r.Success || empty)
            {
                if (File.Exists(target)) File.Delete(target);
                ct.ThrowIfCancellationRequested();
                s.RepairError = r.Error ?? (empty ? "no message could be read from it." : "the copy still has " + r.After.Errors + " error(s).");
                return;
            }
            s.Losses = Losses(r, target);
            s.WorkPath = target; s.Repaired = true;
            s.Note += "; repaired into " + target + " (" + r.ItemsRecovered + " item(s) recovered, " + r.ItemsPartial + " partial, " + r.ItemsLost + " lost)";
            s.CheckErrors = r.After == null ? 0 : r.After.Errors;
        }
    }

    public static class PstImportWellKnown
    {
        static readonly Dictionary<string, string[]> Names = new Dictionary<string, string[]>
        {
            { "inbox", new[] { "Inbox", "Boîte de réception", "Posteingang", "Bandeja de entrada", "Posta in arrivo", "Postvak IN", "Caixa de Entrada" } },
            { "sentitems", new[] { "Sent Items", "Sent", "Éléments envoyés", "Gesendete Elemente", "Elementos enviados", "Posta inviata", "Verzonden items", "Itens Enviados" } },
            { "deleteditems", new[] { "Deleted Items", "Éléments supprimés", "Gelöschte Elemente", "Elementos eliminados", "Posta eliminata", "Verwijderde items", "Itens Excluídos" } },
            { "drafts", new[] { "Drafts", "Brouillons", "Entwürfe", "Borradores", "Bozze", "Concepten", "Rascunhos" } },
            { "outbox", new[] { "Outbox", "Boîte d'envoi", "Postausgang", "Bandeja de salida", "Posta in uscita", "Postvak UIT", "Caixa de Saída" } },
            { "junkemail", new[] { "Junk Email", "Junk E-mail", "Courrier indésirable", "Junk-E-Mail", "Correo no deseado", "Posta indesiderata", "Ongewenste e-mail", "Lixo Eletrónico" } },
            { "calendar", new[] { "Calendar", "Calendrier", "Kalender", "Calendario", "Agenda" } },
            { "contacts", new[] { "Contacts", "Contactos", "Kontakte", "Contatti", "Contactpersonen", "Contatos" } },
            { "tasks", new[] { "Tasks", "Tâches", "Aufgaben", "Tareas", "Attività", "Taken", "Tarefas" } },
            { "notes", new[] { "Notes", "Notizen", "Notas", "Note", "Notities" } },
            { "journal", new[] { "Journal", "Journal", "Tagebuch", "Diario", "Dagboek" } },
        };
        static readonly Dictionary<string, string> ByClass = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
        {
            { "IPF.Appointment", "calendar" }, { "IPF.Contact", "contacts" }, { "IPF.Task", "tasks" }, { "IPF.StickyNote", "notes" }, { "IPF.Journal", "journal" }
        };

        /// <summary>The well-known folders among the folders directly below the top folder: NID of the folder -> name (see the keys of this class).</summary>
        public static Dictionary<uint, string> Classify(PstReader r, PstReaderFolder top)
        {
            var result = new Dictionary<uint, string>();
            // 1. the entry ids of the message store (Deleted Items, Sent Items, Outbox)
            try
            {
                var store = new PstPcReader(r.File.OpenNode(PstFormat.NidMessageStore));
                foreach (var kv in new[] { new KeyValuePair<ushort, string>(0x35E3, "deleteditems"), new KeyValuePair<ushort, string>(0x35E4, "sentitems"), new KeyValuePair<ushort, string>(0x35E2, "outbox") })
                {
                    PstProp p = store.Get(kv.Key);
                    if (p == null || p.Data == null || p.Data.Length < 24) continue;
                    uint nid = BitConverter.ToUInt32(p.Data, p.Data.Length - 4);
                    if (top.Children.Any(c => c.Nid == nid) && !result.ContainsKey(nid) && !result.ContainsValue(kv.Value)) result[nid] = kv.Value;
                }
            }
            catch (Exception) { /* a store without these properties: the names decide */ }
            // 2. the names, then the container class (the first folder of the class)
            foreach (PstReaderFolder c in top.Children)
            {
                if (result.ContainsKey(c.Nid)) continue;
                foreach (var kv in Names)
                {
                    if (result.ContainsValue(kv.Key)) continue;
                    if (!kv.Value.Any(n => string.Equals(n, c.Name, StringComparison.OrdinalIgnoreCase))) continue;
                    if (ByClass.ContainsValue(kv.Key) && !ByClass.Any(b => b.Value == kv.Key && string.Equals(b.Key, c.ContainerClass, StringComparison.OrdinalIgnoreCase))) continue;
                    result[c.Nid] = kv.Key;
                    break;
                }
            }
            foreach (PstReaderFolder c in top.Children)
            {
                string wk;
                if (result.ContainsKey(c.Nid) || c.ContainerClass == null || !ByClass.TryGetValue(c.ContainerClass, out wk) || result.ContainsValue(wk)) continue;
                result[c.Nid] = wk;
            }
            return result;
        }
    }

    public static class PstImportPlanner
    {
        const uint NidIpmSubtree = 0x8022;

        /// <summary>The folder of the PST that holds the user's folders (the IPM subtree, "Top of Personal Folders"), or null.</summary>
        public static PstReaderFolder TopFolder(PstReader r)
        {
            PstReaderFolder root = r.Root;
            PstReaderFolder top = root.Children.FirstOrDefault(c => c.Nid == NidIpmSubtree);
            if (top != null) return top;
            return root.Children.FirstOrDefault(c => (c.Nid & 0x1F) == 2 && !string.Equals(c.Name, "Search Root", StringComparison.OrdinalIgnoreCase));
        }

        static string Norm(string p) { return (p ?? "").Trim('/'); }

        /// <summary>The choice of folders, written the same way every time: the items a file gives depend on nothing else.</summary>
        public static string Choice(PstImportOptions o)
        {
            Func<List<string>, string> list = l => string.Join("|", l.Select(p => p.Trim('/').ToLowerInvariant()).OrderBy(p => p, StringComparer.Ordinal));
            return "include=" + list(o.IncludeFolders) + "; exclude=" + list(o.ExcludeFolders);
        }

        public static string Clean(string name)
        {
            string n = (name ?? "").Replace('/', '_').Replace('\\', '_').Trim();
            return n.Length == 0 ? "(no name)" : n;
        }

        /// <summary>Target path of a PST path (below the top folder): the map (longest prefix), then the target folder in front.</summary>
        public static string MapPath(PstImportOptions o, string root, string pstPath)
        {
            string src = Norm(pstPath), mapped = src;
            if (o.FolderMap != null)
            {
                string best = null, bestValue = null;
                foreach (var kv in o.FolderMap)
                {
                    string k = Norm(kv.Key);
                    bool hit = string.Equals(src, k, StringComparison.OrdinalIgnoreCase) || src.StartsWith(k + "/", StringComparison.OrdinalIgnoreCase);
                    if (hit && (best == null || k.Length > best.Length)) { best = k; bestValue = Norm(kv.Value); }
                }
                if (best != null)
                {
                    string rest = src.Substring(best.Length).TrimStart('/');
                    mapped = rest.Length == 0 ? bestValue : (bestValue.Length == 0 ? rest : bestValue + "/" + rest);
                }
                else mapped = RecoverableItems.Restore(src);
            }
            else mapped = RecoverableItems.Restore(src);
            root = Norm(root);
            if (root.Length == 0) return mapped;
            return mapped.Length == 0 ? root : root + "/" + mapped;
        }

        static IEnumerable<KeyValuePair<string, PstReaderFolder>> Walk(PstReaderFolder top)
        {
            var stack = new Stack<KeyValuePair<string, PstReaderFolder>>();
            stack.Push(new KeyValuePair<string, PstReaderFolder>("", top));
            while (stack.Count > 0)
            {
                var kv = stack.Pop();
                yield return kv;
                for (int i = kv.Value.Children.Count - 1; i >= 0; i--)
                {
                    PstReaderFolder c = kv.Value.Children[i];
                    stack.Push(new KeyValuePair<string, PstReaderFolder>(kv.Key.Length == 0 ? Clean(c.Name) : kv.Key + "/" + Clean(c.Name), c));
                }
            }
        }

        /// <summary>
        /// The folders of one source mapped to the target. <paramref name="tree"/> is the tree of the target (null: nothing is known about it, every folder is to create).
        /// Reads the folder tree of the PST only (no message). A caller that maps several files gives them one filter, to learn which patterns matched nothing at all.
        /// </summary>
        public static List<PstFolderPlan> MapFolders(PstImportOptions o, PstImportSource src, IEnumerable<FolderInfo> tree, string storeName, FolderFilter filter, out string note)
        {
            note = null;
            var plans = new List<PstFolderPlan>();
            var existing = new Dictionary<string, FolderInfo>(StringComparer.OrdinalIgnoreCase);
            var wellKnown = new Dictionary<string, FolderInfo>(StringComparer.OrdinalIgnoreCase);
            if (tree != null)
                foreach (FolderInfo f in tree)
                {
                    if (!existing.ContainsKey(f.Path)) existing[f.Path] = f;
                    if (!string.IsNullOrEmpty(f.WellKnownName) && !wellKnown.ContainsKey(f.WellKnownName)) wellKnown[f.WellKnownName] = f;
                }
            using (PstReader r = PstReader.Open(src.OpenPath))
            {
                PstReaderFolder top = TopFolder(r);
                if (top == null) { note = src.SourcePath + ": no folder tree (no 'Top of Personal Folders'): nothing to import"; return plans; }
                var others = r.Root.Children.Where(c => c.Nid != top.Nid && (c.Nid & 0x1F) == 2 && !string.Equals(c.Name, "Search Root", StringComparison.OrdinalIgnoreCase)).Select(c => c.Name).ToList();
                if (others.Count > 0) note = src.SourcePath + ": not imported (search folders and other folders outside the user's tree): " + string.Join(", ", others);
                Dictionary<uint, string> wk = o.MergeWellKnown ? PstImportWellKnown.Classify(r, top) : new Dictionary<uint, string>();
                Dictionary<uint, string> wkAll = PstImportWellKnown.Classify(r, top);
                string baseRoot = o.TargetFolder;
                if (o.PerFileSubfolder)
                {
                    string store = Clean(string.IsNullOrEmpty(storeName) ? top.Name : storeName);
                    baseRoot = Norm(baseRoot).Length == 0 ? store : Norm(baseRoot) + "/" + store;
                }
                // the target path of the well-known folders that are merged: the folder of the mailbox; below it, the subfolders follow
                var mergedRoot = new Dictionary<string, string>();   // PST path of a merged folder -> target path
                foreach (var kv in Walk(top))
                {
                    PstReaderFolder f = kv.Value;
                    string wkName;
                    wkAll.TryGetValue(f.Nid, out wkName);
                    string target = null;
                    if (o.MergeWellKnown && wk.ContainsKey(f.Nid) && wellKnown.ContainsKey(wk[f.Nid]))
                    {
                        target = wellKnown[wk[f.Nid]].Path;
                        mergedRoot[kv.Key] = target;
                    }
                    else
                    {
                        string parent = kv.Key.Contains('/') ? kv.Key.Substring(0, kv.Key.LastIndexOf('/')) : "";
                        string leaf = kv.Key.Substring(kv.Key.LastIndexOf('/') + 1);
                        string mergedParent;
                        if (kv.Key.Length > 0 && mergedRoot.TryGetValue(parent, out mergedParent)) { target = mergedParent + "/" + leaf; mergedRoot[kv.Key] = target; }
                        else target = MapPath(o, baseRoot, kv.Key);
                    }
                    // a folder that is not chosen is left out, its subfolders are still looked at (they can be chosen by their own pattern)
                    if (filter != null && !filter.Allows(kv.Key)) continue;
                    var fp = new PstFolderPlan
                    {
                        PstId = src.PstId, Nid = f.Nid, PstPath = kv.Key, TargetPath = target, ContainerClass = f.ContainerClass, WellKnown = wkName,
                        Associated = f.AssocCount, Items = f.ContentCount
                    };
                    FolderInfo found;
                    if (existing.TryGetValue(target, out found)) { fp.Exists = true; fp.TargetFolderId = found.Id; }
                    plans.Add(fp);
                }
            }
            return plans;
        }

        /// <summary>
        /// The plan of the whole import, read only: the files (checked), the folders mapped to the target, the number and size of the items (every message is read once,
        /// its big values stay in the file), the folders to create and the estimated duration. Nothing is written and nothing is repaired.
        /// </summary>
        public static PstImportPlan Build(PstImportOptions o, IEnumerable<FolderInfo> tree, IProgress<PstProgress> progress, CancellationToken ct) { return Build(o, tree, null, true, progress, ct); }

        /// <summary>Same; with <paramref name="journal"/>, what an earlier run of the job knows of the files is not looked at again. Without <paramref name="count"/> no message is read: the job lists them itself.</summary>
        public static PstImportPlan Build(PstImportOptions o, IEnumerable<FolderInfo> tree, PstImportJournal journal, bool count, IProgress<PstProgress> progress, CancellationToken ct)
        {
            var plan = new PstImportPlan { Counted = count };
            List<FolderInfo> treeList = tree == null ? null : tree.ToList();
            long jobId = journal == null ? 0 : journal.FindJob(o.JobName);
            plan.Sources = PstImportPrepare.Run(o, jobId == 0 ? (Func<string, PstImportSource>)null : id => journal.GetPst(jobId, id), null, true, progress, ct);
            var existing = new Dictionary<string, FolderInfo>(StringComparer.OrdinalIgnoreCase);
            if (treeList != null) foreach (FolderInfo f in treeList) if (!existing.ContainsKey(f.Path)) existing[f.Path] = f;
            var needed = new List<string>();
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            FolderFilter filter = FolderFilter.Create(o.IncludeFolders, o.ExcludeFolders);
            var ledger = new PstMessageLedger();
            PstRegister register = count && !o.ImportAgain ? PstRegister.For(o) : null;
            if (register != null) foreach (string k in register.PstKeys()) ledger.Add(k, register.Keys(k));
            foreach (PstImportSource src in plan.Sources)
            {
                if (src.ImportedBefore != null) { plan.Notes.Add(src.SourcePath + " was imported into this mailbox before (" + src.ImportedBefore + "): it is not imported again, unless -ImportAgain"); continue; }
                if (src.Finished) { plan.Notes.Add(src.SourcePath + " is finished since an earlier run of this job: it is not read again"); continue; }
                if (src.LeftOut) { plan.Notes.Add("not imported: " + src.SourcePath + " " + src.Why(o.Repair)); continue; }
                if (src.WillRepair)
                {
                    string dir = PstImportPrepare.CopyFolder(o, null);
                    plan.Notes.Add(src.SourcePath + " is damaged (" + src.Note + "): the import repairs it into a temporary copy in " + dir + "; its items are not counted here. " + (PstRepair.MissingRoom(dir, src.Length) ?? ""));
                    continue;
                }
                string note;
                string storeName = null;
                using (PstReader r = PstReader.Open(src.OpenPath)) storeName = r.DisplayName;
                List<PstFolderPlan> folders = MapFolders(o, src, treeList, storeName, filter, out note);
                if (note != null) plan.Notes.Add(note);
                ledger.Begin(src.PstKey, new Guid[0]);
                using (PstReader r = PstReader.Open(src.OpenPath))
                {
                    var byNid = AllFolders(r).ToDictionary(f => f.Nid);
                    foreach (PstFolderPlan fp in folders)
                    {
                        ct.ThrowIfCancellationRequested();
                        long items = 0, bytes = 0, unreadable = 0;
                        if (!count) items = fp.Items;
                        else
                            foreach (PstScanItem it in PstImportScanner.Scan(r, src, byNid[fp.Nid], ct))
                            {
                                if (it.Error != null) { unreadable++; continue; }
                                items++; bytes += it.Size;
                                PstMessagePlace place = it.Key == null ? PstMessagePlace.New : ledger.Next(it.Key.Value, o.SkipDuplicates);
                                if (place == PstMessagePlace.Present) plan.Present++;
                                else if (place == PstMessagePlace.InAnotherPst) plan.Duplicates++;
                            }
                        fp.Items = items; fp.Bytes = bytes;
                        plan.Items += items; plan.Bytes += bytes; plan.Unreadable += unreadable; plan.Associated += fp.Associated;
                        if (progress != null) progress.Report(new PstProgress { Phase = "plan", Items = plan.Items, CurrentFolder = fp.PstPath });
                        plan.Folders.Add(fp);
                        var chain = new List<string>();
                        for (string p = fp.TargetPath; p.Length > 0; p = p.Contains('/') ? p.Substring(0, p.LastIndexOf('/')) : "") chain.Add(p);
                        chain.Reverse();
                        foreach (string p in chain) if (!existing.ContainsKey(p) && seen.Add(p)) needed.Add(p);
                        if (fp.Exists) plan.FoldersExisting++;
                    }
                }
                if (!count) plan.Bytes += src.Length;
            }
            if (filter != null && plan.Sources.Any(s => !s.Finished && !s.LeftOut && !s.WillRepair))
            {
                foreach (string u in filter.Unmatched()) plan.Notes.Add(u + " matches no folder of the PST file(s)");
                if (plan.Folders.Count == 0) plan.Notes.Add("no folder is chosen (" + filter + "): nothing would be imported");
            }
            int below = PstImportFiles.CountBelow(o.PstPaths);
            if (below > 0) plan.Notes.Add(below + " PST file(s) are in the subfolders of the folder given: they are not imported. Give these folders too to import them");
            plan.PathsToCreate = needed.OrderBy(p => p.Count(c => c == '/')).ThenBy(p => p, StringComparer.OrdinalIgnoreCase).ToList();
            plan.EstimatedSeconds = o.AssumedGiBPerHour <= 0 ? 0 : plan.Bytes / (o.AssumedGiBPerHour * 1073741824.0) * 3600.0;
            return plan;
        }

        public static IEnumerable<PstReaderFolder> AllFolders(PstReader r) { return r.AllFolders(); }
    }

    public static class PstImportScanner
    {
        /// <summary>
        /// The messages of a folder (not the folder-associated ones), one at a time: class, subject, size and fingerprint. A message that cannot be read comes back with Error.
        /// The fingerprint identifies the content in the journal: the file, the node and its data blocks (a modified message has other blocks), the identifying properties and the size.
        /// </summary>
        public static IEnumerable<PstScanItem> Scan(PstReader r, PstImportSource src, PstReaderFolder folder, CancellationToken ct)
        {
            foreach (uint nid in r.MessageNids(folder, false))
            {
                ct.ThrowIfCancellationRequested();
                yield return ScanOne(r, src, nid);
            }
        }

        public static PstScanItem ScanOne(PstReader r, PstImportSource src, uint nid)
        {
            var it = new PstScanItem { Nid = nid };
            PstNbtEntry nbt;
            ulong bidData = 0, bidSub = 0;
            if (r.File.TryFindNode(nid, out nbt)) { bidData = nbt.BidData; bidSub = nbt.BidSub; }
            try
            {
                FxMessage m = r.ReadMessage(nid);
                FxImportStream.Prepare(m);
                it.Class = m.GetString(0x001A);
                it.Subject = Printable(m.GetString(0x0037));
                it.Size = FxCodec.PayloadLength(m);
                it.Fingerprint = Fingerprint(src.PstId, nid, bidData, bidSub, m, it.Size);
                it.Key = MessageKey.Of(m);
            }
            catch (OperationCanceledException) { throw; }
            catch (IOException ex) when (PstFileAccess.IsLost(src.OpenPath, nid)) { throw new PstFileLostException(src.OpenPath, ex); }
            catch (Exception ex)
            {
                it.Error = (ex is ArgumentException ? "cannot be expressed as a FastTransfer stream: " : "cannot be read from the PST: ") + ex.Message;
                it.Fingerprint = Fingerprint(src.PstId, nid, bidData, bidSub, null, 0);
            }
            return it;
        }

        public static string Printable(string s)
        {
            if (s == null) return null;
            var sb = new StringBuilder(s.Length);
            foreach (char c in s) if (c >= ' ') sb.Append(c);
            return sb.ToString();
        }

        static readonly ushort[] Identifying = { 0x001A, 0x0037, 0x0039, 0x0E06, 0x1035, 0x300B, 0x3001 };

        static string Fingerprint(string pstId, uint nid, ulong bidData, ulong bidSub, FxMessage m, long size)
        {
            using (var h = IncrementalHash.CreateHash(HashAlgorithmName.SHA256))
            {
                Action<string> add = s => h.AppendData(Encoding.UTF8.GetBytes(s + "\n"));
                add(pstId); add(nid.ToString()); add(bidData.ToString()); add(bidSub.ToString()); add(size.ToString());
                if (m != null)
                    foreach (ushort id in Identifying)
                    {
                        FxProperty p = m.Find(id);
                        if (p == null || p.IsLazy || p.RawLength > 4096) { add(id.ToString("X4") + ":-"); continue; }
                        add(id.ToString("X4") + ":" + Convert.ToBase64String(p.Raw ?? new byte[0]));
                    }
                return BitConverter.ToString(h.GetHashAndReset()).Replace("-", "").ToLowerInvariant();
            }
        }
    }
}
