using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.IO;
using System.IO.Compression;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Windows.Forms;

namespace ExcelFastFix
{
    // ==================== 现代文件夹选择（带地址栏，可粘贴路径） ====================
    [ComImport, Guid("DC1C5A9C-E88A-4DDE-A5A1-60F82A20AEF7")]
    internal class FileOpenDialogClass { }

    [ComImport, Guid("43826D1E-E718-42EE-BC55-A1E261C37BFE"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    internal interface IShellItem
    {
        void BindToHandler(IntPtr pbc, ref Guid bhid, ref Guid riid, out IntPtr ppv);
        void GetParent(out IShellItem ppsi);
        void GetDisplayName(uint sigdnName, [MarshalAs(UnmanagedType.LPWStr)] out string ppszName);
        void GetAttributes(uint sfgaoMask, out uint psfgaoAttribs);
        void Compare(IShellItem psi, uint hint, out int piOrder);
    }

    [ComImport, Guid("D57C7288-D4AD-4768-BE02-9D969532D960"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    internal interface IFileOpenDialog
    {
        [PreserveSig] int Show(IntPtr parent);
        void SetFileTypes(uint cFileTypes, IntPtr rgFilterSpec);
        void SetFileTypeIndex(uint iFileType);
        void GetFileTypeIndex(out uint piFileType);
        void Advise(IntPtr pfde, out uint pdwCookie);
        void Unadvise(uint dwCookie);
        void SetOptions(uint fos);
        void GetOptions(out uint pfos);
        void SetDefaultFolder(IShellItem psi);
        void SetFolder(IShellItem psi);
        void GetFolder(out IShellItem ppsi);
        void GetCurrentSelection(out IShellItem ppsi);
        void SetFileName([MarshalAs(UnmanagedType.LPWStr)] string pszName);
        void GetFileName([MarshalAs(UnmanagedType.LPWStr)] out string pszName);
        void SetTitle([MarshalAs(UnmanagedType.LPWStr)] string pszTitle);
        void SetOkButtonLabel([MarshalAs(UnmanagedType.LPWStr)] string pszText);
        void SetFileNameLabel([MarshalAs(UnmanagedType.LPWStr)] string pszLabel);
        void GetResult(out IShellItem ppsi);
        void AddPlace(IShellItem psi, int fdap);
        void SetDefaultExtension([MarshalAs(UnmanagedType.LPWStr)] string pszDefaultExtension);
        void Close([MarshalAs(UnmanagedType.Error)] int hr);
        void SetClientGuid(ref Guid guid);
        void ClearClientData();
        void SetFilter(IntPtr pFilter);
        void GetResults(out IntPtr ppenum);
        void GetSelectedItems(out IntPtr ppsai);
    }

    internal static class NativeFolder
    {
        private const uint FOS_PICKFOLDERS = 0x20;
        private const uint FOS_FORCEFILESYSTEM = 0x40;
        private const uint FOS_PATHMUSTEXIST = 0x800;
        private const uint SIGDN_FILESYSPATH = 0x80058000;

        public static string Pick(string title, string initial)
        {
            try
            {
                IFileOpenDialog dlg = (IFileOpenDialog)new FileOpenDialogClass();
                uint opts;
                dlg.GetOptions(out opts);
                dlg.SetOptions(opts | FOS_PICKFOLDERS | FOS_FORCEFILESYSTEM | FOS_PATHMUSTEXIST);
                dlg.SetTitle(title);

                if (!string.IsNullOrEmpty(initial) && Directory.Exists(initial))
                {
                    try
                    {
                        Guid iid = typeof(IShellItem).GUID;
                        IntPtr psi;
                        SHCreateItemFromParsingName(initial, IntPtr.Zero, ref iid, out psi);
                        if (psi != IntPtr.Zero)
                        {
                            dlg.SetFolder((IShellItem)Marshal.GetObjectForIUnknown(psi));
                            Marshal.Release(psi);
                        }
                    }
                    catch { }
                }

                if (dlg.Show(IntPtr.Zero) != 0) return null;

                IShellItem item;
                dlg.GetResult(out item);
                string path;
                item.GetDisplayName(SIGDN_FILESYSPATH, out path);
                return path;
            }
            catch
            {
                using (FolderBrowserDialog f = new FolderBrowserDialog())
                {
                    f.Description = title;
                    if (Directory.Exists(initial)) f.SelectedPath = initial;
                    return f.ShowDialog() == DialogResult.OK ? f.SelectedPath : null;
                }
            }
        }

        [DllImport("shell32.dll", CharSet = CharSet.Unicode, PreserveSig = false)]
        private static extern void SHCreateItemFromParsingName(
            [MarshalAs(UnmanagedType.LPWStr)] string pszPath, IntPtr pbc, ref Guid riid, out IntPtr ppv);
    }

    // ==================== 扁平圆角按钮 ====================
    internal class FlatButton : Control
    {
        public Color Accent = Color.FromArgb(37, 99, 235);
        public bool Primary = true;
        private bool hover = false;
        private bool down = false;

        public FlatButton()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint |
                     ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw |
                     ControlStyles.SupportsTransparentBackColor, true);
            BackColor = Color.Transparent;
            Cursor = Cursors.Hand;
            TabStop = false;
        }

        protected override bool ShowFocusCues { get { return false; } }

        protected override void OnMouseEnter(EventArgs e) { hover = true; Invalidate(); base.OnMouseEnter(e); }
        protected override void OnMouseLeave(EventArgs e) { hover = false; down = false; Invalidate(); base.OnMouseLeave(e); }
        protected override void OnMouseDown(MouseEventArgs e) { down = true; Invalidate(); base.OnMouseDown(e); }
        protected override void OnMouseUp(MouseEventArgs e) { down = false; Invalidate(); base.OnMouseUp(e); }

        protected override void OnPaint(PaintEventArgs pe)
        {
            Graphics g = pe.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;

            Color back, fore, border;
            if (!Enabled)
            {
                back = Color.FromArgb(241, 245, 249);
                fore = Color.FromArgb(148, 163, 184);
                border = Color.FromArgb(226, 232, 240);
            }
            else if (Primary)
            {
                back = down ? Darken(Accent, 0.20f) : (hover ? Darken(Accent, 0.10f) : Accent);
                fore = Color.White;
                border = back;
            }
            else
            {
                back = down ? Color.FromArgb(226, 232, 240) : (hover ? Color.FromArgb(241, 245, 249) : Color.White);
                fore = Color.FromArgb(51, 65, 85);
                border = Color.FromArgb(226, 232, 240);
            }

            Rectangle r = new Rectangle(0, 0, Width - 1, Height - 1);
            using (GraphicsPath p = Round(r, 8))
            {
                using (SolidBrush b = new SolidBrush(back)) g.FillPath(b, p);
                using (Pen pen = new Pen(border)) g.DrawPath(pen, p);
            }

            TextRenderer.DrawText(g, Text, Font, r, fore,
                TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding);
        }

        private static Color Darken(Color c, float amt)
        {
            return Color.FromArgb(c.A, (int)(c.R * (1 - amt)), (int)(c.G * (1 - amt)), (int)(c.B * (1 - amt)));
        }

        public static GraphicsPath Round(Rectangle r, int radius)
        {
            GraphicsPath p = new GraphicsPath();
            int d = radius * 2;
            p.AddArc(r.X, r.Y, d, d, 180, 90);
            p.AddArc(r.Right - d, r.Y, d, d, 270, 90);
            p.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90);
            p.AddArc(r.X, r.Bottom - d, d, d, 90, 90);
            p.CloseFigure();
            return p;
        }
    }

    // ==================== 拖放区 ====================
    internal class DropZone : Panel
    {
        public bool Hot = false;
        public string Title = "把 Excel 文件或文件夹拖到这里";
        public string Sub = "支持多选 / 支持整个文件夹（含子文件夹）";

        public void SetText(string t, string s) { Title = t; Sub = s; Invalidate(); }

        public DropZone()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint |
                     ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            BackColor = Color.White;
            AllowDrop = true;
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;

            Color border = Hot ? Color.FromArgb(37, 99, 235) : Color.FromArgb(203, 213, 225);
            Color fill = Hot ? Color.FromArgb(239, 246, 255) : Color.FromArgb(250, 251, 252);

            Rectangle r = new Rectangle(1, 1, Width - 3, Height - 3);
            using (GraphicsPath p = FlatButton.Round(r, 12))
            {
                using (SolidBrush b = new SolidBrush(fill)) g.FillPath(b, p);
                using (Pen pen = new Pen(border, 2)) { pen.DashStyle = DashStyle.Dash; g.DrawPath(pen, p); }
            }

            using (Font f1 = new Font("Microsoft YaHei UI", 12F))
            using (Font f2 = new Font("Microsoft YaHei UI", 9F))
            {
                Rectangle rt = new Rectangle(0, Height / 2 - 26, Width, 26);
                TextRenderer.DrawText(g, Title, f1, rt, Color.FromArgb(30, 41, 59),
                    TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
                Rectangle rs = new Rectangle(0, Height / 2 + 2, Width, 20);
                TextRenderer.DrawText(g, Sub, f2, rs, Color.FromArgb(120, 130, 145),
                    TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
            }
        }
    }

    // ==================== 主窗口 ====================
    public class MainForm : Form
    {
        private DropZone drop;
        private FlatButton btnFolder, btnFiles, btnOut, btnStart, btnClear;
        private TextBox txtDst;
        private CheckBox chkKeepTree, chkOverwrite, chkUnmerge, chkTrimTopEmpty;
        private NumericUpDown numSkipTopRows;
        private Panel progressHost;
        private Label lblStatus, lblSelection;
        private RichTextBox log;

        private readonly List<string> pickedFiles = new List<string>();
        private string pickedFolder = "";
        private Thread worker;
        private volatile bool stopping = false;
        private int okCount, failCount, skipCount;
        private int progressValue = 0, progressMax = 1;

        private static readonly Color Bg = Color.FromArgb(248, 250, 252);
        private static readonly Color Accent = Color.FromArgb(37, 99, 235);
        private static readonly Color TextDark = Color.FromArgb(17, 24, 39);
        private static readonly Color TextMuted = Color.FromArgb(107, 114, 128);

        public MainForm()
        {
            Text = "Excel 快速修复";
            ClientSize = new Size(920, 736);
            StartPosition = FormStartPosition.CenterScreen;
            BackColor = Bg;
            Font = new Font("Microsoft YaHei UI", 9F);
            MinimumSize = new Size(820, 656);
            DoubleBuffered = true;

            // 标题
            Label title = new Label();
            title.Text = "Excel 快速修复";
            title.Font = new Font("Microsoft YaHei UI", 19F, FontStyle.Bold);
            title.ForeColor = TextDark;
            title.Left = 32; title.Top = 24; title.Width = 400; title.Height = 38;

            Label sub = new Label();
            sub.Text = "把飞书导出的 Excel 中 inlineStr（内联字符串）转成 sharedStrings（共享字符串）";
            sub.Font = new Font("Microsoft YaHei UI", 9F);
            sub.ForeColor = TextMuted;
            sub.Left = 34; sub.Top = 64; sub.Width = 800; sub.Height = 20;

            // 拖放区
            drop = new DropZone();
            drop.Left = 32; drop.Top = 96; drop.Width = 856; drop.Height = 132;
            drop.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            drop.DragEnter += delegate(object s, DragEventArgs e)
            {
                if (e.Data.GetDataPresent(DataFormats.FileDrop)) { e.Effect = DragDropEffects.Copy; drop.Hot = true; drop.Invalidate(); }
            };
            drop.DragLeave += delegate { drop.Hot = false; drop.Invalidate(); };
            drop.DragDrop += delegate(object s, DragEventArgs e) { drop.Hot = false; drop.Invalidate(); HandleDrop(e); };

            // 选择按钮
            btnFolder = new FlatButton();
            btnFolder.Text = "选择文件夹"; btnFolder.Primary = false;
            btnFolder.Font = new Font("Microsoft YaHei UI", 10F);
            btnFolder.Left = 32; btnFolder.Top = 244; btnFolder.Width = 150; btnFolder.Height = 42;
            btnFolder.Click += delegate { PickFolder(); };

            btnFiles = new FlatButton();
            btnFiles.Text = "选择文件"; btnFiles.Primary = false;
            btnFiles.Font = new Font("Microsoft YaHei UI", 10F);
            btnFiles.Left = 192; btnFiles.Top = 244; btnFiles.Width = 130; btnFiles.Height = 42;
            btnFiles.Click += delegate { PickFiles(); };

            btnClear = new FlatButton();
            btnClear.Text = "清空"; btnClear.Primary = false;
            btnClear.Left = 332; btnClear.Top = 244; btnClear.Width = 90; btnClear.Height = 42;
            btnClear.Click += delegate { pickedFiles.Clear(); pickedFolder = ""; UpdateSelection(); };

            lblSelection = new Label();
            lblSelection.Text = "尚未选择";
            lblSelection.ForeColor = TextMuted;
            lblSelection.Left = 442; lblSelection.Top = 254; lblSelection.Width = 440; lblSelection.Height = 22;
            lblSelection.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;

            // 输出目录
            Label lo = new Label();
            lo.Text = "输出目录";
            lo.Font = new Font("Microsoft YaHei UI", 10F);
            lo.ForeColor = TextDark;
            lo.Left = 32; lo.Top = 306; lo.Width = 90;

            txtDst = new TextBox();
            txtDst.Left = 130; txtDst.Top = 303; txtDst.Width = 618;
            txtDst.Height = 30;
            txtDst.Font = new Font("Microsoft YaHei UI", 10F);
            txtDst.BorderStyle = BorderStyle.FixedSingle;
            txtDst.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            txtDst.TextChanged += delegate { };

            btnOut = new FlatButton();
            btnOut.Text = "浏览"; btnOut.Primary = false;
            btnOut.Left = 756; btnOut.Top = 299; btnOut.Width = 132; btnOut.Height = 34;
            btnOut.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            btnOut.Click += delegate
            {
                string p = NativeFolder.Pick("选择输出文件夹", txtDst.Text.Trim());
                if (p != null) txtDst.Text = p;
            };

            chkKeepTree = new CheckBox();
            chkKeepTree.Text = "保留原有子文件夹结构";
            chkKeepTree.Checked = true;
            chkKeepTree.ForeColor = TextMuted;
            chkKeepTree.Left = 130; chkKeepTree.Top = 344; chkKeepTree.Width = 260;

            chkOverwrite = new CheckBox();
            chkOverwrite.Text = "覆盖已存在的输出文件";
            chkOverwrite.Checked = false;
            chkOverwrite.ForeColor = TextMuted;
            chkOverwrite.Left = 400; chkOverwrite.Top = 344; chkOverwrite.Width = 240;

            chkUnmerge = new CheckBox();
            chkUnmerge.Text = "取消合并单元格并填充值";
            chkUnmerge.Checked = false;
            chkUnmerge.ForeColor = TextMuted;
            chkUnmerge.Left = 130; chkUnmerge.Top = 374; chkUnmerge.Width = 220;

            chkTrimTopEmpty = new CheckBox();
            chkTrimTopEmpty.Text = "删除顶部空白行（使标题行置顶）";
            chkTrimTopEmpty.Checked = false;
            chkTrimTopEmpty.ForeColor = TextMuted;
            chkTrimTopEmpty.Left = 360; chkTrimTopEmpty.Top = 374; chkTrimTopEmpty.Width = 260;

            Label lblSkip = new Label();
            lblSkip.Text = "跳过顶部前";
            lblSkip.ForeColor = TextMuted;
            lblSkip.Left = 635; lblSkip.Top = 377; lblSkip.Width = 76; lblSkip.Height = 20;

            numSkipTopRows = new NumericUpDown();
            numSkipTopRows.Minimum = 0; numSkipTopRows.Maximum = 100; numSkipTopRows.Value = 0;
            numSkipTopRows.Left = 712; numSkipTopRows.Top = 374; numSkipTopRows.Width = 56;

            Label lblSkipUnit = new Label();
            lblSkipUnit.Text = "行";
            lblSkipUnit.ForeColor = TextMuted;
            lblSkipUnit.Left = 774; lblSkipUnit.Top = 377; lblSkipUnit.Width = 24; lblSkipUnit.Height = 20;

            // 开始按钮
            btnStart = new FlatButton();
            btnStart.Text = "开始处理";
            btnStart.Primary = true; btnStart.Accent = Accent;
            btnStart.Font = new Font("Microsoft YaHei UI", 11F, FontStyle.Bold);
            btnStart.Left = 32; btnStart.Top = 412; btnStart.Width = 160; btnStart.Height = 46;
            btnStart.Click += delegate { StartWork(); };

            lblStatus = new Label();
            lblStatus.Text = "就绪";
            lblStatus.ForeColor = TextMuted;
            lblStatus.Left = 208; lblStatus.Top = 426; lblStatus.Width = 680; lblStatus.Height = 22;
            lblStatus.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;

            // 进度条
            progressHost = new Panel();
            progressHost.Left = 32; progressHost.Top = 468; progressHost.Width = 856; progressHost.Height = 8;
            progressHost.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            progressHost.BackColor = Bg;
            progressHost.Paint += delegate(object s, PaintEventArgs e)
            {
                Graphics g = e.Graphics;
                g.SmoothingMode = SmoothingMode.AntiAlias;
                Rectangle track = new Rectangle(0, 0, progressHost.Width - 1, progressHost.Height - 1);
                using (GraphicsPath p = FlatButton.Round(track, 4))
                using (SolidBrush b = new SolidBrush(Color.FromArgb(226, 232, 240)))
                    g.FillPath(b, p);

                int w = (int)(progressHost.Width * (progressMax <= 0 ? 0.0 : (double)progressValue / progressMax));
                if (w > 4)
                {
                    Rectangle fill = new Rectangle(0, 0, Math.Min(w, progressHost.Width) - 1, progressHost.Height - 1);
                    using (GraphicsPath p2 = FlatButton.Round(fill, 4))
                    using (SolidBrush b2 = new SolidBrush(Accent))
                        g.FillPath(b2, p2);
                }
            };

            // 日志（圆角白卡）
            Panel logHost = new Panel();
            logHost.Left = 32; logHost.Top = 490; logHost.Width = 856; logHost.Height = 216;
            logHost.Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right;
            logHost.BackColor = Bg;
            logHost.Paint += delegate(object s, PaintEventArgs e)
            {
                Graphics g = e.Graphics;
                g.SmoothingMode = SmoothingMode.AntiAlias;
                Rectangle r = new Rectangle(0, 0, logHost.Width - 1, logHost.Height - 1);
                using (GraphicsPath p = FlatButton.Round(r, 10))
                {
                    using (SolidBrush b = new SolidBrush(Color.White)) g.FillPath(b, p);
                    using (Pen pen = new Pen(Color.FromArgb(226, 232, 240))) g.DrawPath(pen, p);
                }
            };

            log = new RichTextBox();
            log.Left = 14; log.Top = 12; log.Width = 828; log.Height = 192;
            log.Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right;
            log.ReadOnly = true;
            log.BorderStyle = BorderStyle.None;
            log.BackColor = Color.White;
            log.ForeColor = Color.FromArgb(51, 65, 85);
            log.Font = new Font("Consolas", 9F);
            log.WordWrap = false;

            Controls.Add(title); Controls.Add(sub);
            Controls.Add(drop);
            Controls.Add(btnFolder); Controls.Add(btnFiles); Controls.Add(btnClear);
            Controls.Add(lo); Controls.Add(txtDst); Controls.Add(btnOut);
            Controls.Add(chkKeepTree); Controls.Add(chkOverwrite);
            Controls.Add(chkUnmerge); Controls.Add(chkTrimTopEmpty);
            Controls.Add(lblSkip); Controls.Add(numSkipTopRows); Controls.Add(lblSkipUnit);
            Controls.Add(btnStart); Controls.Add(lblStatus);
            Controls.Add(progressHost); Controls.Add(logHost); logHost.Controls.Add(log);

            AllowDrop = true;
            DragEnter += delegate(object s, DragEventArgs e)
            {
                if (e.Data.GetDataPresent(DataFormats.FileDrop)) e.Effect = DragDropEffects.Copy;
            };
            DragDrop += delegate(object s, DragEventArgs e) { HandleDrop(e); };
        }

        // ---------- 选择 ----------
        private void PickFolder()
        {
            string p = NativeFolder.Pick("选择源文件夹（含子文件夹）", pickedFolder);
            if (p != null) { pickedFiles.Clear(); pickedFolder = p; UpdateSelection(); }
        }

        private void PickFiles()
        {
            using (OpenFileDialog d = new OpenFileDialog())
            {
                d.Title = "选择 Excel 文件（可多选）";
                d.Filter = "Excel 文件|*.xlsx;*.xlsm;*.xls;*.xlsb|所有文件|*.*";
                d.Multiselect = true;
                if (Directory.Exists(pickedFolder)) d.InitialDirectory = pickedFolder;
                if (d.ShowDialog() == DialogResult.OK)
                {
                    pickedFolder = "";
                    pickedFiles.Clear();
                    pickedFiles.AddRange(d.FileNames);
                    UpdateSelection();
                }
            }
        }

        private void HandleDrop(DragEventArgs e)
        {
            string[] drops = (string[])e.Data.GetData(DataFormats.FileDrop);
            if (drops == null || drops.Length == 0) return;

            List<string> excel = new List<string>();
            string folder = "";
            foreach (string p in drops)
            {
                if (Directory.Exists(p) && folder == "") folder = p;
                else if (File.Exists(p) && IsExcel(p)) excel.Add(p);
            }

            if (excel.Count > 0) { pickedFolder = ""; pickedFiles.Clear(); pickedFiles.AddRange(excel); }
            else if (folder != "") { pickedFiles.Clear(); pickedFolder = folder; }
            UpdateSelection();
        }

        private static bool IsExcel(string p)
        {
            string e = Path.GetExtension(p).ToLowerInvariant();
            return e == ".xlsx" || e == ".xlsm" || e == ".xls" || e == ".xlsb";
        }

        private void UpdateSelection()
        {
            if (pickedFiles.Count > 0)
            {
                drop.SetText(string.Format("已选择 {0} 个文件", pickedFiles.Count),
                             "点「开始处理」开始，或重新拖入以更换");
                return;
            }

            if (pickedFolder.Length > 0)
            {
                int n = 0;
                try { List<string> tmp = new List<string>(); CollectFiles(pickedFolder, tmp, false, txtDst.Text.Trim()); n = tmp.Count; }
                catch { }
                drop.SetText("已选择整个文件夹",
                             string.Format("{0}    ·    共 {1} 个 Excel 文件", Shorten(pickedFolder), n));
                return;
            }

            drop.SetText("把 Excel 文件或文件夹拖到这里", "支持多选 / 支持整个文件夹（含子文件夹）");
        }

        private static string Shorten(string p)
        {
            if (p.Length <= 46) return p;
            return "…" + p.Substring(p.Length - 45);
        }

        // ---------- 开始 ----------
        private void StartWork()
        {
            string dst = txtDst.Text.Trim();

            List<string> files = new List<string>();
            string baseDir = "";

            if (pickedFiles.Count > 0)
            {
                foreach (string f in pickedFiles) if (File.Exists(f)) files.Add(f);
                baseDir = files.Count > 0 ? CommonRoot(files) : "";
            }
            else if (pickedFolder.Length > 0 && Directory.Exists(pickedFolder))
            {
                baseDir = pickedFolder;
                CollectFiles(pickedFolder, files, true, dst);
            }
            else
            {
                MessageBox.Show("请先拖入文件/文件夹，或点「选择文件夹」。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            if (files.Count == 0) { MessageBox.Show("没有找到 Excel 文件。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information); return; }
            if (dst.Length == 0) { MessageBox.Show("请选择输出目录。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning); return; }
            if (!Directory.Exists(dst)) { try { Directory.CreateDirectory(dst); } catch (Exception ex) { MessageBox.Show("输出目录无法创建：" + ex.Message); return; } }

            okCount = failCount = skipCount = 0;
            stopping = false;
            btnStart.Enabled = false;
            progressMax = files.Count; progressValue = 0; progressHost.Invalidate();
            log.Clear();
            Log(string.Format("共 {0} 个文件", files.Count));
            Log("输出：" + dst);
            Log("----------------------------------------");

            ConvertOptions opts = new ConvertOptions();
            opts.UnmergeFill = chkUnmerge.Checked;
            opts.TrimTopEmptyRows = chkTrimTopEmpty.Checked;
            opts.SkipTopRows = (int)numSkipTopRows.Value;
            opts.English = false;

            worker = new Thread(delegate () { Run(baseDir, dst, files, opts); });
            worker.IsBackground = true;
            worker.Start();
        }

        private static string CommonRoot(List<string> files)
        {
            if (files.Count == 0) return "";
            if (files.Count == 1) return Path.GetDirectoryName(files[0]);
            string[] dirs = new string[files.Count];
            for (int i = 0; i < files.Count; i++) dirs[i] = Path.GetDirectoryName(files[i]);
            Array.Sort(dirs, StringComparer.OrdinalIgnoreCase);
            string a = dirs[0], b = dirs[dirs.Length - 1];
            int n = Math.Min(a.Length, b.Length), k = 0;
            while (k < n && char.ToLowerInvariant(a[k]) == char.ToLowerInvariant(b[k])) k++;
            string s = a.Substring(0, k);
            int last = s.LastIndexOf('\\');
            if (last > 2) s = s.Substring(0, last);
            return s.Length >= 3 ? s : Path.GetPathRoot(dirs[0]);
        }

        private void CollectFiles(string dir, List<string> result, bool logErr, string exclude)
        {
            if (!string.IsNullOrEmpty(exclude))
            {
                try
                {
                    string a = Path.GetFullPath(dir).TrimEnd(Path.DirectorySeparatorChar);
                    string b = Path.GetFullPath(exclude).TrimEnd(Path.DirectorySeparatorChar);
                    if (string.Equals(a, b, StringComparison.OrdinalIgnoreCase)) return;
                }
                catch { }
            }
            try
            {
                foreach (string f in Directory.GetFiles(dir)) if (IsExcel(f)) result.Add(f);
                foreach (string d in Directory.GetDirectories(dir)) CollectFiles(d, result, logErr, exclude);
            }
            catch (Exception ex) { if (logErr) Log("跳过目录：" + dir + " — " + ex.Message); }
        }

        private void Run(string src, string dst, List<string> files, ConvertOptions opts)
        {
            try
            {
                int idx = 0;
                foreach (string f in files)
                {
                    idx++;
                    if (stopping) { Log("已停止"); break; }

                    string rel = f.StartsWith(src, StringComparison.OrdinalIgnoreCase)
                        ? f.Substring(src.Length).TrimStart('\\')
                        : Path.GetFileName(f);
                    string outPath = chkKeepTree.Checked ? Path.Combine(dst, rel) : Path.Combine(dst, Path.GetFileName(f));
                    string outDir = Path.GetDirectoryName(outPath);
                    if (!Directory.Exists(outDir)) Directory.CreateDirectory(outDir);

                    if (string.Equals(Path.GetFullPath(f), Path.GetFullPath(outPath), StringComparison.OrdinalIgnoreCase))
                    { skipCount++; Log("跳过（源=输出）：" + rel); continue; }

                    if (File.Exists(outPath) && !chkOverwrite.Checked)
                    { skipCount++; Log("跳过（已存在，勾选「覆盖」可重做）：" + rel); continue; }
                    SetStatus(string.Format("({0}/{1})  {2}", idx, files.Count, rel));
                    System.Diagnostics.Stopwatch sw = System.Diagnostics.Stopwatch.StartNew();
                    try
                    {
                        string msg;
                        bool ok = XlsxFix.Convert(f, outPath, opts, out msg);
                        sw.Stop();
                        if (ok) { okCount++; Log(string.Format("✓ {0}   {1:N2}s   {2}", rel, sw.Elapsed.TotalSeconds, msg)); }
                        else { failCount++; Log(string.Format("✗ {0} — {1}", rel, msg)); }
                    }
                    catch (Exception ex) { failCount++; Log("✗ " + rel + " — " + ex.Message); }

                    progressValue = idx; progressHost.Invalidate();
                }
            }
            finally
            {
                try
                {
                    SetStatus(string.Format("完成：成功 {0}，失败 {1}，跳过 {2}", okCount, failCount, skipCount));
                    Log("----------------------------------------");
                    Log(string.Format("完成：成功 {0}，失败 {1}，跳过 {2}", okCount, failCount, skipCount));
                    btnStart.BeginInvoke(new Action(delegate { btnStart.Enabled = true; }));
                }
                catch { }
            }
        }

        private void Log(string s)
        {
            if (log.InvokeRequired) { log.BeginInvoke(new Action<string>(Log), s); return; }
            log.AppendText(DateTime.Now.ToString("HH:mm:ss") + "   " + s + Environment.NewLine);
            log.ScrollToCaret();
        }

        private void SetStatus(string s)
        {
            if (lblStatus.InvokeRequired) { lblStatus.BeginInvoke(new Action<string>(SetStatus), s); return; }
            lblStatus.Text = s;
        }

        [STAThread]
        public static int Main(string[] args)
        {
            if (args != null && args.Length > 0)
            {
                return CliRunner.Run(args, false);
            }
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new MainForm());
            return 0;
        }
    }
}
