// =============================================================================
//  Mailbox Transfer - console, view models of the browse component
// -----------------------------------------------------------------------------
//  Compiled by Initialize-MbtGuiTypes (MailboxTransfer.Gui.Core.ps1) with Add-Type, once per process. Not part of the engine unit: it has no
//  dependency on the engine and none on WPF (INotifyPropertyChanged only), so the engine stays free of GUI code.
//
//  FolderNode  a folder of the tree with a tri-state tick. Ticking a folder ticks the folders below it (the engine's IncludeSubfolders);
//              ticking some messages of a folder (Picks) makes it, and the folders above it, indeterminate. A folder whose children are not
//              read yet carries a placeholder; ticking it is remembered and given to the children when they are read.
//  MessageRow  a row of the list of a folder.
//  LineRow     a line of a list of mailboxes (Many mailboxes): what it asks for, and how far its job is.
//  LineBook    the lines of such a list, and the ones shown (all, working, to look at, complete, waiting).
// =============================================================================
using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Linq;

namespace MailboxTransferGui
{
    public class Bindable : INotifyPropertyChanged
    {
        public event PropertyChangedEventHandler PropertyChanged;
        protected void Raise(string name) { var h = PropertyChanged; if (h != null) h(this, new PropertyChangedEventArgs(name)); }
    }

    public sealed class FolderNode : Bindable
    {
        public string Id;
        public string Glyph { get; set; }
        public string Sub { get; set; }
        /// <summary>The engine object (BrowseFolder) or the fake one.</summary>
        public object Tag;
        public bool IsRoot { get; set; }
        public string Kind { get; set; }
        /// <summary>Headers only (auxiliary archive): subjects, senders and text are not available before the export.</summary>
        public bool HeadersOnly;
        public FolderNode Parent;
        public ObservableCollection<FolderNode> Children { get; private set; }
        public readonly Dictionary<string, long> Picks = new Dictionary<string, long>();
        public readonly Dictionary<string, object> PickRows = new Dictionary<string, object>();
        /// <summary>Raised when the user opens a node whose children are not read yet.</summary>
        public static event Action<FolderNode> ExpandRequested;
        /// <summary>Raised when a tick changes (the selection tray and the footer follow).</summary>
        public static event Action SelectionChanged;

        string name; long count; long sizeBytes = -1; bool own; bool? check = false;
        bool expanded, selected, dim, loaded = true, loading;
        string status;

        public bool ChildrenNotRead { get { return !loaded; } }

        public string Name { get { return name; } set { name = value; Raise("Name"); } }
        public long Count { get { return count; } set { count = value; Raise("Count"); Raise("CountText"); } }
        public long SizeBytes { get { return sizeBytes; } set { sizeBytes = value; Raise("SizeBytes"); Raise("SizeText"); } }
        public string Status { get { return status; } set { status = value; Raise("Status"); } }
        public bool Dim { get { return dim; } set { dim = value; Raise("Dim"); } }
        public string CountText { get { return IsRoot || count <= 0 ? "" : count.ToString("N0", System.Globalization.CultureInfo.InvariantCulture); } }
        public string SizeText { get { return IsRoot || count <= 0 ? "" : (sizeBytes < 0 ? "size unknown" : FormatBytes(sizeBytes)); } }
        public bool HasPlaceholder { get { return Children.Count == 1 && Children[0].Id == "\u0000placeholder"; } }
        /// <summary>"Visible" / "Collapsed" as text: WPF converts it, and this file stays free of WPF types.</summary>
        public string CheckVisibility { get { return IsRoot || Id == "\u0000placeholder" ? "Collapsed" : "Visible"; } }
        public string SubVisibility { get { return string.IsNullOrEmpty(Sub) ? "Collapsed" : "Visible"; } }

        public bool IsExpanded
        {
            get { return expanded; }
            set
            {
                if (expanded == value) return;
                expanded = value; Raise("IsExpanded");
                if (value && !loaded && !loading) { loading = true; var h = ExpandRequested; if (h != null) h(this); }
            }
        }
        public bool IsSelected { get { return selected; } set { selected = value; Raise("IsSelected"); } }

        /// <summary>The folder (and the folders below it) ticked as a whole.</summary>
        public bool OwnAll { get { return own; } }

        /// <summary>True: the folder and everything below it; null: some of it; false: nothing. Two-way with the box.</summary>
        public bool? Check
        {
            get { return check; }
            set
            {
                if (IsRoot) return;
                SetAll(value == true);
                if (Parent != null) Parent.Refresh();
                Notify();
            }
        }

        public FolderNode(string id, string name, long count, long sizeBytes)
        {
            Id = id; this.name = name; this.count = count; this.sizeBytes = sizeBytes; Glyph = ""; Children = new ObservableCollection<FolderNode>();
        }

        public void MarkNotRead()
        {
            loaded = false; loading = false;
            Children.Clear();
            Children.Add(new FolderNode("\u0000placeholder", "Reading folders...", 0, -1) { Dim = true, Parent = this });
        }

        /// <summary>The hidden folder of deleted items (Recoverable Items) at the first level of a mailbox.</summary>
        public bool IsRecoverable { get; set; }

        /// <summary>Puts one folder before the children already read; the ticks of the others stay.</summary>
        public void AddFirstChild(FolderNode kid)
        {
            kid.Parent = this;
            Children.Insert(0, kid);
            if (own) kid.SetAll(true);
            Refresh();
            Notify();
        }

        /// <summary>Takes one folder away, with its ticks; the ticks of the others stay.</summary>
        public void RemoveChild(FolderNode kid)
        {
            if (!Children.Remove(kid)) return;
            Refresh();
            Notify();
        }

        /// <summary>Gives the children read lazily; they inherit the tick of the folder.</summary>
        public void SetChildren(IEnumerable<FolderNode> kids)
        {
            Children.Clear();
            foreach (var k in kids) { k.Parent = this; Children.Add(k); if (own) k.SetAll(true); }
            loaded = true; loading = false;
            Raise("ChildrenNotRead");
            Refresh(); if (Parent != null) Parent.Refresh();
            Notify();
        }

        public void SetLoadFailed(string message)
        {
            Children.Clear();
            Children.Add(new FolderNode("\u0000placeholder", message, 0, -1) { Dim = true, Parent = this });
            loading = false;
        }

        void SetAll(bool on)
        {
            own = on;
            if (on) { Picks.Clear(); PickRows.Clear(); }
            foreach (var c in Children) if (c.Id != "\u0000placeholder") c.SetAll(on);
            if (!on) { Picks.Clear(); PickRows.Clear(); }
            Compute();
        }

        void Compute()
        {
            bool? v;
            var kids = Children.Where(c => c.Id != "\u0000placeholder").ToList();
            if (own && kids.All(c => c.check == true)) v = true;
            else if (own || Picks.Count > 0 || kids.Any(c => c.check != false)) v = null;
            else v = false;
            if (own && kids.Count > 0 && !kids.All(c => c.check == true)) v = null;
            if (check != v) { check = v; Raise("Check"); }
        }

        /// <summary>Recomputes this node and the nodes above it after a child changed.</summary>
        public void Refresh()
        {
            Compute();
            if (Parent != null) Parent.Refresh();
        }

        public void TickWholeFolder(bool on)
        {
            SetAll(on);
            if (Parent != null) Parent.Refresh();
            Notify();
        }

        /// <summary>"Select all the messages of this folder": the messages of this folder only, not the folders below it.</summary>
        public void TickOwnOnly(bool on)
        {
            own = on; Picks.Clear(); PickRows.Clear();
            Compute();
            if (Parent != null) Parent.Refresh();
            Notify();
        }

        public static void Notify() { var h = SelectionChanged; if (h != null) h(); }

        public IEnumerable<FolderNode> Descendants()
        {
            yield return this;
            foreach (var c in Children) { if (c.Id == "\u0000placeholder") continue; foreach (var d in c.Descendants()) yield return d; }
        }

        public static string FormatBytes(long bytes)
        {
            if (bytes < 0) return "unknown";
            string[] units = { "B", "KiB", "MiB", "GiB", "TiB" };
            double v = bytes; int u = 0;
            while (v >= 1024 && u < units.Length - 1) { v /= 1024; u++; }
            if (u == 0) return v.ToString("0") + " B";
            string s = v >= 10 * 1024 * 1024 * 1024.0 || u < 3 ? v.ToString(u >= 3 && v >= 10 ? "0.0" : "0", System.Globalization.CultureInfo.InvariantCulture) : v.ToString("0.##", System.Globalization.CultureInfo.InvariantCulture);
            if (u >= 3 && v < 10) s = v.ToString("0.##", System.Globalization.CultureInfo.InvariantCulture);
            return s + " " + units[u];
        }
    }

    public sealed class MessageRow : Bindable
    {
        public string Id;
        public object Tag;
        public string From { get; set; }
        public string Address { get; set; }
        public string Subject { get; set; }
        public string SizeText { get; set; }
        public string DateText { get; set; }
        public long SizeBytes;
        public bool HasAttachment { get; set; }
        public string AttachmentGlyph { get { return HasAttachment ? "" : ""; } }
        public bool SubjectNa { get; set; }
        /// <summary>The date the list shows (received, else created): what the period of an export is compared with.</summary>
        public DateTimeOffset? When;
        bool outsidePeriod;
        /// <summary>True when an export period is chosen and this message is outside it: the row is greyed and says so.</summary>
        public bool OutsidePeriod
        {
            get { return outsidePeriod; }
            set { if (outsidePeriod == value) return; outsidePeriod = value; Raise("OutsidePeriod"); }
        }
        /// <summary>"Collapsed" for a list whose messages cannot be ticked one by one (a PST or .eml files to import: the folders are what is chosen).</summary>
        public string CheckVisibility { get; set; } = "Visible";
        bool isChecked;
        public Action<MessageRow> Toggled;
        public bool IsChecked
        {
            get { return isChecked; }
            set { if (isChecked == value) return; isChecked = value; Raise("IsChecked"); var h = Toggled; if (h != null) h(this); }
        }
        /// <summary>Sets the box without telling the folder (used when the list is built from the folder's picks).</summary>
        public void SetCheckedQuietly(bool value) { isChecked = value; Raise("IsChecked"); }
    }

    /// <summary>One line of a list of mailboxes. State: ready, problem (the list as it is read), waiting, running, complete, partial, failed (the job of the line).</summary>
    public sealed class LineRow : Bindable
    {
        public int Line { get; set; }
        public string Name { get; set; }
        public string Detail { get; set; }
        public string Place { get; set; }
        /// <summary>The name of the job folder of the line, empty before it starts.</summary>
        public string Job { get; set; }
        string state = "ready", stateText = "", message = "";
        double percent = -1;
        public string State { get { return state; } set { if (state == value) return; state = value; Raise("State"); Raise("BarVisibility"); } }
        public string StateText { get { return stateText; } set { if (stateText == value) return; stateText = value; Raise("StateText"); } }
        /// <summary>What went wrong, or what to know, in one sentence.</summary>
        public string Message { get { return message; } set { value = value ?? ""; if (message == value) return; message = value; Raise("Message"); Raise("MessageVisibility"); } }
        /// <summary>0 to 100, or -1 when it is not known.</summary>
        public double Percent { get { return percent; } set { if (percent == value) return; percent = value; Raise("Percent"); Raise("BarVisibility"); } }
        public string BarVisibility { get { return percent >= 0 && state == "running" ? "Visible" : "Collapsed"; } }
        public string MessageVisibility { get { return message.Length > 0 ? "Visible" : "Collapsed"; } }

        internal void Take(LineRow news) { Job = news.Job; State = news.State; StateText = news.StateText; Message = news.Message; Percent = news.Percent; }
    }

    /// <summary>The lines of a list of mailboxes in the order of the list, and the ones a filter shows. The news of the jobs change the lines in place: the list on screen keeps its place and its selection.</summary>
    public sealed class LineBook
    {
        readonly List<LineRow> all = new List<LineRow>();
        readonly Dictionary<int, LineRow> byLine = new Dictionary<int, LineRow>();
        string filter = "all";

        public ObservableCollection<LineRow> Shown { get; private set; }
        public string Filter { get { return filter; } set { filter = value ?? "all"; Rebuild(); } }
        public int Total { get { return all.Count; } }

        public LineBook() { Shown = new ObservableCollection<LineRow>(); }

        public void Load(IEnumerable<LineRow> lines)
        {
            all.Clear(); byLine.Clear(); filter = "all";
            foreach (LineRow r in lines) { all.Add(r); byLine[r.Line] = r; }
            Rebuild();
        }

        public void Merge(IEnumerable<LineRow> news)
        {
            foreach (LineRow n in news)
            {
                LineRow have;
                if (byLine.TryGetValue(n.Line, out have)) have.Take(n);
                else { all.Add(n); byLine[n.Line] = n; }
            }
            Follow();
        }

        public int Count(string which) { return all.Count(r => Matches(r, which)); }

        /// <summary>How far the whole list is, 0 to 1: a line that has ended counts for one, a line that works for what it has done.</summary>
        public double Progress()
        {
            if (all.Count == 0) return 0;
            return all.Sum(r => Matches(r, "complete") || Matches(r, "look") ? 1 : r.State == "running" ? Math.Max(0, r.Percent) / 100 : 0) / all.Count;
        }

        static bool Matches(LineRow r, string which)
        {
            switch (which)
            {
                case "working": return r.State == "running";
                case "look": return r.State == "problem" || r.State == "partial" || r.State == "failed";
                case "complete": return r.State == "complete";
                case "waiting": return r.State == "waiting";
                default: return true;
            }
        }

        void Rebuild()
        {
            Shown.Clear();
            foreach (LineRow r in all) if (Matches(r, filter)) Shown.Add(r);
        }

        /// <summary>Puts in and takes out only the lines whose state changed for the filter.</summary>
        void Follow()
        {
            int at = 0;
            foreach (LineRow r in all)
            {
                bool shown = at < Shown.Count && ReferenceEquals(Shown[at], r);
                if (Matches(r, filter)) { if (!shown) Shown.Insert(at, r); at++; }
                else if (shown) Shown.RemoveAt(at);
            }
        }
    }
}
