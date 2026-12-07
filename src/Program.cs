using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Windows.Forms;
using System.Xml;
using Microsoft.Win32;
using OneNoteApplication = Microsoft.Office.Interop.OneNote.ApplicationClass;
using OneNoteHierarchyScope = Microsoft.Office.Interop.OneNote.HierarchyScope;

[assembly: AssemblyTitle("OneNote 转 Obsidian")]
[assembly: AssemblyDescription("将 OneNote 桌面版笔记本导出为 Obsidian Markdown")]
[assembly: AssemblyCompany("MacTian")]
[assembly: AssemblyProduct("OneNote to Obsidian")]
[assembly: AssemblyCopyright("Copyright © 2026 MacTian")]
[assembly: AssemblyVersion("1.0.0.0")]
[assembly: AssemblyFileVersion("1.0.0.0")]

namespace OneNoteToObsidian
{
    internal static class Program
    {
        [STAThread]
        private static void Main(string[] args)
        {
            AppDomain.CurrentDomain.AssemblyResolve += EmbeddedAssemblies.Resolve;

            if (args.Length > 0 && String.Equals(args[0], "--self-test", StringComparison.OrdinalIgnoreCase))
            {
                string reportPath = args.Length > 1 ? args[1] : Path.Combine(Path.GetTempPath(), "OneNoteToObsidian-selftest.txt");
                Environment.ExitCode = SelfTest.Run(reportPath);
                return;
            }

            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new MainForm());
        }
    }

    internal static class EmbeddedAssemblies
    {
        private const string OneNoteInteropResourceName =
            "OneNoteToObsidian.Microsoft.Office.Interop.OneNote.dll";

        public static Assembly Resolve(object sender, ResolveEventArgs args)
        {
            AssemblyName requested = new AssemblyName(args.Name);
            if (!String.Equals(
                requested.Name,
                "Microsoft.Office.Interop.OneNote",
                StringComparison.OrdinalIgnoreCase))
            {
                return null;
            }

            Assembly current = Assembly.GetExecutingAssembly();
            using (Stream stream = current.GetManifestResourceStream(OneNoteInteropResourceName))
            {
                if (stream == null)
                {
                    return null;
                }

                byte[] assemblyBytes = new byte[stream.Length];
                int offset = 0;
                while (offset < assemblyBytes.Length)
                {
                    int read = stream.Read(assemblyBytes, offset, assemblyBytes.Length - offset);
                    if (read <= 0)
                    {
                        break;
                    }
                    offset += read;
                }
                return Assembly.Load(assemblyBytes);
            }
        }
    }

    internal enum OneNoteStatusKind
    {
        Neutral,
        Ready,
        Warning,
        Error,
        Busy
    }

    internal sealed class OneNoteProbeResult
    {
        public OneNoteStatusKind Status;
        public string Caption;
        public string Detail;
        public int NotebookCount;
        public int ProcessCount;
        public bool DesktopInstalled;
    }

    internal static class OneNoteProbe
    {
        private const string EmbeddedScriptName = "OneNoteToObsidian.Exporter.ps1";

        public static OneNoteProbeResult Probe()
        {
            OneNoteProbeResult result = new OneNoteProbeResult();
            result.Status = OneNoteStatusKind.Warning;
            result.Caption = "正在检测";
            result.Detail = "正在检查 OneNote 桌面版连接状态。";

            Process[] processes = new Process[0];
            try
            {
                processes = Process.GetProcessesByName("ONENOTE");
            }
            catch
            {
            }

            result.ProcessCount = processes.Length;
            result.DesktopInstalled = IsDesktopOneNoteInstalled();

            bool sawUwp = false;
            bool sawDesktopProcess = false;
            for (int i = 0; i < processes.Length; i++)
            {
                string processPath = null;
                try
                {
                    processPath = processes[i].MainModule.FileName;
                }
                catch
                {
                }

                if (!String.IsNullOrEmpty(processPath) &&
                    processPath.IndexOf("WindowsApps", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    sawUwp = true;
                }
                else
                {
                    sawDesktopProcess = true;
                }
            }

            if (processes.Length == 0)
            {
                if (result.DesktopInstalled)
                {
                    result.Status = OneNoteStatusKind.Warning;
                    result.Caption = "OneNote 尚未启动";
                    result.Detail = "已安装 OneNote 桌面版，请先打开 OneNote，并至少打开一个笔记本。";
                }
                else
                {
                    result.Status = OneNoteStatusKind.Error;
                    result.Caption = "未检测到 OneNote 桌面版";
                    result.Detail = "未找到 OneNote 桌面版。不支持应用商店版 OneNote for Windows 10/11。";
                }
                return result;
            }

            if (!sawDesktopProcess && sawUwp)
            {
                result.Status = OneNoteStatusKind.Error;
                result.Caption = "当前是应用商店版 OneNote";
                result.Detail = "该版本不提供桌面自动化接口。请安装并打开 Microsoft 365、2016 或 2021 桌面版 OneNote。";
                return result;
            }

            OneNoteApplication app = null;
            try
            {
                app = new OneNoteApplication();
                string hierarchyXml;
                app.GetHierarchy(String.Empty, OneNoteHierarchyScope.hsPages, out hierarchyXml);
                if (String.IsNullOrEmpty(hierarchyXml))
                {
                    result.Status = OneNoteStatusKind.Warning;
                    result.Caption = "OneNote 尚未加载笔记本";
                    result.Detail = "OneNote 已连接，但没有读取到笔记本。请打开至少一个笔记本并等待同步完成。";
                    return result;
                }

                XmlDocument document = new XmlDocument();
                document.LoadXml(hierarchyXml);
                int notebookCount = document.SelectNodes("//*[local-name()='Notebook']").Count;
                result.NotebookCount = notebookCount;

                if (notebookCount == 0)
                {
                    result.Status = OneNoteStatusKind.Warning;
                    result.Caption = "没有打开的笔记本";
                    result.Detail = "OneNote 桌面版已连接，但当前没有打开的笔记本。请先在 OneNote 中打开笔记本。";
                }
                else
                {
                    result.Status = OneNoteStatusKind.Ready;
                    result.Caption = "OneNote 已连接";
                    result.Detail = "已检测到 " + notebookCount.ToString() + " 个打开的笔记本，可以开始转换。";
                }
            }
            catch (Exception ex)
            {
                result.Status = OneNoteStatusKind.Warning;
                result.Caption = "OneNote 自动化接口不可用";
                result.Detail = "检测到 OneNote 进程，但连接失败。请稍等几秒后重试，必要时重启 OneNote。 " + ex.Message;
            }
            finally
            {
                ReleaseComObject(app);
            }

            return result;
        }

        public static string ReadEmbeddedScript()
        {
            Assembly assembly = Assembly.GetExecutingAssembly();
            using (Stream stream = assembly.GetManifestResourceStream(EmbeddedScriptName))
            {
                if (stream == null)
                {
                    throw new InvalidOperationException("程序内缺少转换引擎资源。");
                }

                using (StreamReader reader = new StreamReader(stream, Encoding.UTF8, true))
                {
                    return reader.ReadToEnd();
                }
            }
        }

        private static bool IsDesktopOneNoteInstalled()
        {
            string[] registryKeys = new string[]
            {
                @"HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\ONENOTE.EXE",
                @"HKEY_LOCAL_MACHINE\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\App Paths\ONENOTE.EXE"
            };

            for (int i = 0; i < registryKeys.Length; i++)
            {
                try
                {
                    object value = Registry.GetValue(registryKeys[i], String.Empty, null);
                    string path = value as string;
                    if (!String.IsNullOrEmpty(path) && File.Exists(path))
                    {
                        return true;
                    }
                }
                catch
                {
                }
            }

            string[] commonPaths = new string[]
            {
                Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles), @"Microsoft Office\root\Office16\ONENOTE.EXE"),
                Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86), @"Microsoft Office\root\Office16\ONENOTE.EXE"),
                Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles), @"Microsoft Office\Office16\ONENOTE.EXE")
            };

            for (int i = 0; i < commonPaths.Length; i++)
            {
                try
                {
                    if (File.Exists(commonPaths[i]))
                    {
                        return true;
                    }
                }
                catch
                {
                }
            }

            return false;
        }

        private static void ReleaseComObject(object value)
        {
            if (value == null)
            {
                return;
            }

            try
            {
                if (Marshal.IsComObject(value))
                {
                    Marshal.ReleaseComObject(value);
                }
            }
            catch
            {
            }
        }
    }

    internal sealed class AppSettings
    {
        public string ExportPath;
        public bool BackupExisting;
        public bool OpenFolderAfterExport;

        public AppSettings()
        {
            ExportPath = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments),
                @"Obsidian\MyKnowledge");
            BackupExisting = false;
            OpenFolderAfterExport = true;
        }

        public static string SettingsFilePath
        {
            get
            {
                return Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                    @"OneNoteToObsidian\settings.ini");
            }
        }

        public static AppSettings Load()
        {
            AppSettings settings = new AppSettings();
            try
            {
                if (!File.Exists(SettingsFilePath))
                {
                    return settings;
                }

                string[] lines = File.ReadAllLines(SettingsFilePath, Encoding.UTF8);
                for (int i = 0; i < lines.Length; i++)
                {
                    string line = lines[i];
                    int separator = line.IndexOf('=');
                    if (separator <= 0)
                    {
                        continue;
                    }

                    string key = line.Substring(0, separator).Trim();
                    string value = line.Substring(separator + 1).Trim();
                    if (String.Equals(key, "ExportPath", StringComparison.OrdinalIgnoreCase) && value.Length > 0)
                    {
                        settings.ExportPath = value;
                    }
                    else if (String.Equals(key, "BackupExisting", StringComparison.OrdinalIgnoreCase))
                    {
                        settings.BackupExisting = String.Equals(value, "true", StringComparison.OrdinalIgnoreCase);
                    }
                    else if (String.Equals(key, "OpenFolderAfterExport", StringComparison.OrdinalIgnoreCase))
                    {
                        settings.OpenFolderAfterExport = String.Equals(value, "true", StringComparison.OrdinalIgnoreCase);
                    }
                }
            }
            catch
            {
            }

            return settings;
        }

        public void Save()
        {
            try
            {
                string directory = Path.GetDirectoryName(SettingsFilePath);
                if (!Directory.Exists(directory))
                {
                    Directory.CreateDirectory(directory);
                }

                string content =
                    "ExportPath=" + ExportPath + Environment.NewLine +
                    "BackupExisting=" + (BackupExisting ? "true" : "false") + Environment.NewLine +
                    "OpenFolderAfterExport=" + (OpenFolderAfterExport ? "true" : "false") + Environment.NewLine;
                File.WriteAllText(SettingsFilePath, content, new UTF8Encoding(false));
            }
            catch
            {
            }
        }
    }

    internal sealed class BorderedPanel : Panel
    {
        private Color borderColor;
        private int cornerRadius;

        public BorderedPanel()
        {
            borderColor = Color.FromArgb(222, 228, 233);
            cornerRadius = 8;
            SetStyle(
                ControlStyles.AllPaintingInWmPaint |
                ControlStyles.OptimizedDoubleBuffer |
                ControlStyles.ResizeRedraw |
                ControlStyles.UserPaint,
                true);
        }

        public Color BorderColor
        {
            get { return borderColor; }
            set
            {
                borderColor = value;
                Invalidate();
            }
        }

        public int CornerRadius
        {
            get { return cornerRadius; }
            set
            {
                cornerRadius = value;
                Invalidate();
            }
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
            Rectangle borderRectangle = new Rectangle(0, 0, Width - 1, Height - 1);
            using (GraphicsPath path = UiGeometry.CreateRoundedRectangle(borderRectangle, cornerRadius))
            using (Pen pen = new Pen(borderColor))
            {
                e.Graphics.DrawPath(pen, path);
            }
        }
    }

    internal sealed class StatusPill : Control
    {
        private OneNoteStatusKind kind;
        private string caption;

        public StatusPill()
        {
            kind = OneNoteStatusKind.Neutral;
            caption = "等待检测";
            SetStyle(
                ControlStyles.AllPaintingInWmPaint |
                ControlStyles.OptimizedDoubleBuffer |
                ControlStyles.ResizeRedraw |
                ControlStyles.SupportsTransparentBackColor |
                ControlStyles.UserPaint,
                true);
            BackColor = Color.Transparent;
            Font = new Font("Microsoft YaHei UI", 9.5F, FontStyle.Bold);
            Height = 34;
        }

        public OneNoteStatusKind Kind
        {
            get { return kind; }
            set
            {
                kind = value;
                Invalidate();
            }
        }

        public string Caption
        {
            get { return caption; }
            set
            {
                caption = value ?? String.Empty;
                Invalidate();
            }
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
            Color accent = UiColors.ForStatus(kind);
            Color fill = UiGeometry.MixColor(accent, Color.White, 0.90);
            Rectangle rectangle = new Rectangle(0, 0, Width - 1, Height - 1);

            using (GraphicsPath path = UiGeometry.CreateRoundedRectangle(rectangle, Height / 2))
            using (SolidBrush fillBrush = new SolidBrush(fill))
            using (Pen borderPen = new Pen(UiGeometry.MixColor(accent, Color.White, 0.66)))
            {
                e.Graphics.FillPath(fillBrush, path);
                e.Graphics.DrawPath(borderPen, path);
            }

            using (SolidBrush dotBrush = new SolidBrush(accent))
            {
                e.Graphics.FillEllipse(dotBrush, 14, Height / 2 - 4, 8, 8);
            }

            Rectangle textRectangle = new Rectangle(30, 0, Width - 40, Height);
            TextRenderer.DrawText(
                e.Graphics,
                caption,
                Font,
                textRectangle,
                UiColors.TextPrimary,
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis);
        }
    }

    internal static class UiColors
    {
        public static readonly Color Header = Color.FromArgb(24, 49, 69);
        public static readonly Color HeaderAccent = Color.FromArgb(46, 166, 135);
        public static readonly Color Page = Color.FromArgb(244, 247, 249);
        public static readonly Color Panel = Color.White;
        public static readonly Color Border = Color.FromArgb(220, 227, 233);
        public static readonly Color TextPrimary = Color.FromArgb(36, 48, 59);
        public static readonly Color TextSecondary = Color.FromArgb(101, 116, 128);
        public static readonly Color Primary = Color.FromArgb(20, 125, 98);
        public static readonly Color PrimaryHover = Color.FromArgb(16, 107, 84);
        public static readonly Color Secondary = Color.FromArgb(237, 242, 245);
        public static readonly Color Warning = Color.FromArgb(184, 117, 27);
        public static readonly Color Danger = Color.FromArgb(186, 62, 54);
        public static readonly Color Info = Color.FromArgb(45, 100, 145);
        public static readonly Color HintBackground = Color.FromArgb(255, 249, 229);
        public static readonly Color HintBorder = Color.FromArgb(231, 202, 110);

        public static Color ForStatus(OneNoteStatusKind kind)
        {
            switch (kind)
            {
                case OneNoteStatusKind.Ready:
                    return Primary;
                case OneNoteStatusKind.Warning:
                    return Warning;
                case OneNoteStatusKind.Error:
                    return Danger;
                case OneNoteStatusKind.Busy:
                    return Info;
                default:
                    return Color.FromArgb(111, 124, 135);
            }
        }
    }

    internal static class UiGeometry
    {
        public static GraphicsPath CreateRoundedRectangle(Rectangle rectangle, int radius)
        {
            int diameter = Math.Max(1, Math.Min(radius * 2, Math.Min(rectangle.Width, rectangle.Height)));
            GraphicsPath path = new GraphicsPath();
            Rectangle arc = new Rectangle(rectangle.X, rectangle.Y, diameter, diameter);

            path.AddArc(arc, 180, 90);
            arc.X = rectangle.Right - diameter;
            path.AddArc(arc, 270, 90);
            arc.Y = rectangle.Bottom - diameter;
            path.AddArc(arc, 0, 90);
            arc.X = rectangle.Left;
            path.AddArc(arc, 90, 90);
            path.CloseFigure();
            return path;
        }

        public static Color MixColor(Color first, Color second, double secondWeight)
        {
            double clamped = Math.Max(0.0, Math.Min(1.0, secondWeight));
            int red = (int)Math.Round(first.R * (1.0 - clamped) + second.R * clamped);
            int green = (int)Math.Round(first.G * (1.0 - clamped) + second.G * clamped);
            int blue = (int)Math.Round(first.B * (1.0 - clamped) + second.B * clamped);
            return Color.FromArgb(red, green, blue);
        }
    }

    internal sealed class MainForm : Form
    {
        private readonly System.Windows.Forms.Timer statusTimer;
        private readonly ToolTip toolTip;
        private readonly StatusPill statusPill;
        private readonly Label statusDetailLabel;
        private readonly Button detectButton;
        private readonly TextBox pathTextBox;
        private readonly Button browseButton;
        private readonly CheckBox backupCheckBox;
        private readonly CheckBox openAfterCheckBox;
        private readonly Button convertButton;
        private readonly Button openFolderButton;
        private readonly ProgressBar progressBar;
        private readonly Label progressLabel;
        private readonly RichTextBox logBox;

        private bool probing;
        private bool exporting;
        private int logLineCount;
        private int lastProgressValue;
        private int lastProgressMaximum;
        private string lastError;
        private string lastCompletionSummary;
        private string lastExportPath;
        private string exportTempDirectory;
        private Process exportProcess;
        private OneNoteProbeResult lastProbeResult;

        public MainForm()
        {
            Text = "OneNote 转 Obsidian";
            ClientSize = new Size(860, 720);
            MinimumSize = new Size(780, 680);
            StartPosition = FormStartPosition.CenterScreen;
            BackColor = UiColors.Page;
            Font = new Font("Microsoft YaHei UI", 9F, FontStyle.Regular);
            AutoScaleMode = AutoScaleMode.Dpi;
            DoubleBuffered = true;

            try
            {
                Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath);
            }
            catch
            {
            }

            statusTimer = new System.Windows.Forms.Timer();
            statusTimer.Interval = 4000;
            statusTimer.Tick += delegate { BeginProbe(false); };

            toolTip = new ToolTip();
            toolTip.AutoPopDelay = 7000;
            toolTip.InitialDelay = 350;
            toolTip.ReshowDelay = 100;

            Panel header = BuildHeader();
            Controls.Add(header);

            TableLayoutPanel root = new TableLayoutPanel();
            root.Dock = DockStyle.Fill;
            root.BackColor = UiColors.Page;
            root.Padding = new Padding(24, 18, 24, 18);
            root.ColumnCount = 1;
            root.RowCount = 5;
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 52F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 104F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 138F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 94F));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            Controls.Add(root);
            root.BringToFront();

            BorderedPanel hintPanel = BuildHintPanel();
            hintPanel.Dock = DockStyle.Fill;
            hintPanel.Margin = new Padding(0, 0, 0, 12);
            root.Controls.Add(hintPanel, 0, 0);

            BorderedPanel statusPanel = new BorderedPanel();
            statusPanel.Dock = DockStyle.Fill;
            statusPanel.Margin = new Padding(0, 0, 0, 12);
            statusPanel.BackColor = UiColors.Panel;
            root.Controls.Add(statusPanel, 0, 1);

            statusPill = new StatusPill();
            statusPill.Location = new Point(18, 16);
            statusPill.Size = new Size(250, 34);
            statusPanel.Controls.Add(statusPill);

            detectButton = CreateSecondaryButton("立即检测", 92);
            detectButton.Location = new Point(statusPanel.Width - 112, 15);
            detectButton.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            detectButton.Click += delegate { BeginProbe(true); };
            statusPanel.Controls.Add(detectButton);
            toolTip.SetToolTip(detectButton, "重新检查 OneNote 进程、自动化接口和已打开的笔记本。");

            statusDetailLabel = new Label();
            statusDetailLabel.Location = new Point(20, 59);
            statusDetailLabel.Size = new Size(statusPanel.Width - 40, 30);
            statusDetailLabel.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            statusDetailLabel.ForeColor = UiColors.TextSecondary;
            statusDetailLabel.AutoEllipsis = true;
            statusPanel.Controls.Add(statusDetailLabel);
            statusPanel.Resize += delegate
            {
                detectButton.Left = statusPanel.ClientSize.Width - detectButton.Width - 18;
                statusDetailLabel.Width = statusPanel.ClientSize.Width - 40;
            };

            BorderedPanel settingsPanel = new BorderedPanel();
            settingsPanel.Dock = DockStyle.Fill;
            settingsPanel.Margin = new Padding(0, 0, 0, 12);
            settingsPanel.BackColor = UiColors.Panel;
            root.Controls.Add(settingsPanel, 0, 2);

            Label pathLabel = new Label();
            pathLabel.Text = "导出路径";
            pathLabel.Font = new Font("Microsoft YaHei UI", 9F, FontStyle.Bold);
            pathLabel.ForeColor = UiColors.TextPrimary;
            pathLabel.Location = new Point(18, 14);
            pathLabel.AutoSize = true;
            settingsPanel.Controls.Add(pathLabel);

            pathTextBox = new TextBox();
            pathTextBox.Location = new Point(20, 40);
            pathTextBox.Size = new Size(settingsPanel.Width - 144, 30);
            pathTextBox.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            pathTextBox.BorderStyle = BorderStyle.FixedSingle;
            pathTextBox.Font = new Font("Microsoft YaHei UI", 9.5F, FontStyle.Regular);
            pathTextBox.TextChanged += delegate
            {
                UpdateActionState();
                UpdateOpenFolderButton();
            };
            settingsPanel.Controls.Add(pathTextBox);

            browseButton = CreateSecondaryButton("选择文件夹", 104);
            browseButton.Location = new Point(settingsPanel.Width - 122, 39);
            browseButton.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            browseButton.Click += delegate { SelectExportFolder(); };
            settingsPanel.Controls.Add(browseButton);
            toolTip.SetToolTip(browseButton, "选择 Obsidian 仓库或任意导出目录。");

            backupCheckBox = new CheckBox();
            backupCheckBox.Text = "转换前备份已有内容";
            backupCheckBox.Location = new Point(18, 88);
            backupCheckBox.AutoSize = true;
            backupCheckBox.ForeColor = UiColors.TextSecondary;
            settingsPanel.Controls.Add(backupCheckBox);

            openAfterCheckBox = new CheckBox();
            openAfterCheckBox.Text = "完成后打开导出目录";
            openAfterCheckBox.Location = new Point(210, 88);
            openAfterCheckBox.AutoSize = true;
            openAfterCheckBox.ForeColor = UiColors.TextSecondary;
            settingsPanel.Controls.Add(openAfterCheckBox);

            settingsPanel.Resize += delegate
            {
                pathTextBox.Width = settingsPanel.ClientSize.Width - 164;
                browseButton.Left = settingsPanel.ClientSize.Width - browseButton.Width - 18;
            };

            BorderedPanel actionPanel = new BorderedPanel();
            actionPanel.Dock = DockStyle.Fill;
            actionPanel.Margin = new Padding(0, 0, 0, 12);
            actionPanel.BackColor = UiColors.Panel;
            root.Controls.Add(actionPanel, 0, 3);

            convertButton = CreatePrimaryButton("一键转换为 Obsidian", 210);
            convertButton.Location = new Point(18, 15);
            convertButton.Height = 44;
            convertButton.Font = new Font("Microsoft YaHei UI", 10.5F, FontStyle.Bold);
            convertButton.Click += delegate { ConvertClicked(); };
            actionPanel.Controls.Add(convertButton);
            toolTip.SetToolTip(convertButton, "将 OneNote 中当前打开的全部笔记本导出为 Markdown。");

            openFolderButton = CreateSecondaryButton("打开目录", 96);
            openFolderButton.Location = new Point(240, 20);
            openFolderButton.Height = 34;
            openFolderButton.Click += delegate { OpenExportFolder(); };
            actionPanel.Controls.Add(openFolderButton);

            progressBar = new ProgressBar();
            progressBar.Location = new Point(20, 70);
            progressBar.Size = new Size(actionPanel.Width - 250, 12);
            progressBar.Anchor = AnchorStyles.Left | AnchorStyles.Right | AnchorStyles.Top;
            progressBar.Style = ProgressBarStyle.Blocks;
            actionPanel.Controls.Add(progressBar);

            progressLabel = new Label();
            progressLabel.Text = "等待开始";
            progressLabel.Location = new Point(actionPanel.Width - 220, 62);
            progressLabel.Size = new Size(200, 24);
            progressLabel.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            progressLabel.TextAlign = ContentAlignment.MiddleRight;
            progressLabel.ForeColor = UiColors.TextSecondary;
            actionPanel.Controls.Add(progressLabel);

            actionPanel.Resize += delegate
            {
                progressBar.Width = Math.Max(180, actionPanel.ClientSize.Width - 264);
                progressLabel.Left = actionPanel.ClientSize.Width - progressLabel.Width - 18;
            };

            BorderedPanel logPanel = new BorderedPanel();
            logPanel.Dock = DockStyle.Fill;
            logPanel.Margin = new Padding(0);
            logPanel.BackColor = UiColors.Panel;
            root.Controls.Add(logPanel, 0, 4);

            Label logTitle = new Label();
            logTitle.Text = "运行日志";
            logTitle.Font = new Font("Microsoft YaHei UI", 9F, FontStyle.Bold);
            logTitle.ForeColor = UiColors.TextPrimary;
            logTitle.Location = new Point(18, 12);
            logTitle.AutoSize = true;
            logPanel.Controls.Add(logTitle);

            logBox = new RichTextBox();
            logBox.Location = new Point(18, 38);
            logBox.Size = new Size(logPanel.Width - 36, logPanel.Height - 54);
            logBox.Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right;
            logBox.BorderStyle = BorderStyle.None;
            logBox.BackColor = UiColors.Panel;
            logBox.ForeColor = UiColors.TextSecondary;
            logBox.Font = new Font("Microsoft YaHei UI", 8.8F, FontStyle.Regular);
            logBox.ReadOnly = true;
            logBox.DetectUrls = false;
            logBox.HideSelection = false;
            logPanel.Controls.Add(logBox);
            logPanel.Resize += delegate
            {
                logBox.Width = logPanel.ClientSize.Width - 36;
                logBox.Height = logPanel.ClientSize.Height - 54;
            };

            LoadSettingsIntoUi();
            AppendLog("工具已就绪，正在检测 OneNote 连接状态。");
            UpdateActionState();
            UpdateOpenFolderButton();

            Shown += delegate
            {
                BeginProbe(true);
                statusTimer.Start();
            };
            FormClosing += MainFormClosing;
            backupCheckBox.CheckedChanged += delegate { SaveSettingsFromUi(); };
            openAfterCheckBox.CheckedChanged += delegate { SaveSettingsFromUi(); };
            pathTextBox.Leave += delegate { SaveSettingsFromUi(); };
        }

        private Panel BuildHeader()
        {
            Panel header = new Panel();
            header.Dock = DockStyle.Top;
            header.Height = 104;
            header.BackColor = UiColors.Header;

            Panel accent = new Panel();
            accent.BackColor = UiColors.HeaderAccent;
            accent.Location = new Point(26, 25);
            accent.Size = new Size(4, 53);
            header.Controls.Add(accent);

            Label title = new Label();
            title.Text = "OneNote 转 Obsidian";
            title.ForeColor = Color.White;
            title.Font = new Font("Microsoft YaHei UI", 19F, FontStyle.Bold);
            title.AutoSize = true;
            title.Location = new Point(42, 20);
            header.Controls.Add(title);

            Label version = new Label();
            version.Text = "v1.0.0  免安装";
            version.ForeColor = Color.FromArgb(185, 208, 218);
            version.Font = new Font("Microsoft YaHei UI", 8.8F, FontStyle.Regular);
            version.AutoSize = true;
            version.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            version.Location = new Point(header.Width - 110, 29);
            header.Controls.Add(version);

            Label subtitle = new Label();
            subtitle.Text = "打开 OneNote 桌面版，选择导出路径，然后一键转换。";
            subtitle.ForeColor = Color.FromArgb(195, 213, 222);
            subtitle.Font = new Font("Microsoft YaHei UI", 9F, FontStyle.Regular);
            subtitle.AutoSize = true;
            subtitle.Location = new Point(43, 62);
            header.Controls.Add(subtitle);

            header.Resize += delegate
            {
                version.Left = header.ClientSize.Width - version.Width - 28;
            };

            return header;
        }

        private BorderedPanel BuildHintPanel()
        {
            BorderedPanel hintPanel = new BorderedPanel();
            hintPanel.BackColor = UiColors.HintBackground;
            hintPanel.BorderColor = UiColors.HintBorder;

            Label hintLabel = new Label();
            hintLabel.Text = "使用前请先打开 OneNote 桌面版，并确保至少一个笔记本已打开；转换过程中请保持 OneNote 运行。";
            hintLabel.Dock = DockStyle.Fill;
            hintLabel.Padding = new Padding(18, 0, 18, 0);
            hintLabel.TextAlign = ContentAlignment.MiddleLeft;
            hintLabel.ForeColor = Color.FromArgb(104, 79, 24);
            hintLabel.Font = new Font("Microsoft YaHei UI", 9F, FontStyle.Regular);
            hintPanel.Controls.Add(hintLabel);
            return hintPanel;
        }

        private Button CreatePrimaryButton(string text, int width)
        {
            Button button = new Button();
            button.Text = text;
            button.Width = width;
            button.Height = 38;
            button.FlatStyle = FlatStyle.Flat;
            button.FlatAppearance.BorderSize = 0;
            button.BackColor = UiColors.Primary;
            button.ForeColor = Color.White;
            button.Cursor = Cursors.Hand;
            button.Font = new Font("Microsoft YaHei UI", 9.2F, FontStyle.Bold);
            button.MouseEnter += delegate
            {
                if (button.Enabled)
                {
                    button.BackColor = UiColors.PrimaryHover;
                }
            };
            button.MouseLeave += delegate
            {
                button.BackColor = UiColors.Primary;
            };
            button.EnabledChanged += delegate
            {
                button.BackColor = button.Enabled ? UiColors.Primary : Color.FromArgb(170, 184, 180);
            };
            return button;
        }

        private Button CreateSecondaryButton(string text, int width)
        {
            Button button = new Button();
            button.Text = text;
            button.Width = width;
            button.Height = 32;
            button.FlatStyle = FlatStyle.Flat;
            button.FlatAppearance.BorderSize = 1;
            button.FlatAppearance.BorderColor = UiColors.Border;
            button.BackColor = UiColors.Secondary;
            button.ForeColor = UiColors.TextPrimary;
            button.Cursor = Cursors.Hand;
            button.Font = new Font("Microsoft YaHei UI", 9F, FontStyle.Regular);
            button.MouseEnter += delegate
            {
                if (button.Enabled)
                {
                    button.BackColor = Color.FromArgb(226, 234, 239);
                }
            };
            button.MouseLeave += delegate
            {
                button.BackColor = UiColors.Secondary;
            };
            return button;
        }

        private void LoadSettingsIntoUi()
        {
            AppSettings settings = AppSettings.Load();
            pathTextBox.Text = settings.ExportPath;
            backupCheckBox.Checked = settings.BackupExisting;
            openAfterCheckBox.Checked = settings.OpenFolderAfterExport;
        }

        private void SaveSettingsFromUi()
        {
            AppSettings settings = new AppSettings();
            settings.ExportPath = pathTextBox.Text.Trim();
            settings.BackupExisting = backupCheckBox.Checked;
            settings.OpenFolderAfterExport = openAfterCheckBox.Checked;
            settings.Save();
        }

        private void SelectExportFolder()
        {
            using (FolderBrowserDialog dialog = new FolderBrowserDialog())
            {
                dialog.Description = "选择 Obsidian 仓库或 OneNote 导出目录";
                dialog.ShowNewFolderButton = true;
                dialog.SelectedPath = Directory.Exists(pathTextBox.Text)
                    ? pathTextBox.Text
                    : Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);

                if (dialog.ShowDialog(this) == DialogResult.OK)
                {
                    pathTextBox.Text = dialog.SelectedPath;
                    SaveSettingsFromUi();
                }
            }
        }

        private void BeginProbe(bool manual)
        {
            if (probing || exporting || IsDisposed)
            {
                return;
            }

            probing = true;
            detectButton.Enabled = false;
            if (manual)
            {
                SetStatus(OneNoteStatusKind.Busy, "正在检测", "正在检查 OneNote 桌面版连接与笔记本加载状态。");
            }

            Thread thread = new Thread(delegate()
            {
                OneNoteProbeResult result = OneNoteProbe.Probe();
                try
                {
                    if (!IsDisposed)
                    {
                        BeginInvoke(new Action(delegate { ApplyProbeResult(result, manual); }));
                    }
                }
                catch
                {
                }
            });
            thread.IsBackground = true;
            thread.SetApartmentState(ApartmentState.STA);
            thread.Start();
        }

        private void ApplyProbeResult(OneNoteProbeResult result, bool manual)
        {
            probing = false;
            detectButton.Enabled = !exporting;
            if (exporting)
            {
                return;
            }

            OneNoteProbeResult previous = lastProbeResult;
            lastProbeResult = result;
            SetStatus(result.Status, result.Caption, result.Detail);

            bool changed =
                previous == null ||
                previous.Status != result.Status ||
                previous.NotebookCount != result.NotebookCount;
            if (manual || changed)
            {
                if (result.Status == OneNoteStatusKind.Ready)
                {
                    AppendLog("连接正常：检测到 " + result.NotebookCount.ToString() + " 个已打开的笔记本。");
                }
                else if (result.Status == OneNoteStatusKind.Warning)
                {
                    AppendLog(result.Caption + "：" + result.Detail);
                }
                else if (result.Status == OneNoteStatusKind.Error)
                {
                    AppendLog(result.Caption + "：" + result.Detail);
                }
            }

            UpdateActionState();
        }

        private void SetStatus(OneNoteStatusKind kind, string caption, string detail)
        {
            statusPill.Kind = kind;
            statusPill.Caption = caption;
            statusDetailLabel.Text = detail;
            statusDetailLabel.ForeColor = kind == OneNoteStatusKind.Error
                ? UiColors.Danger
                : UiColors.TextSecondary;
        }

        private void ConvertClicked()
        {
            if (exporting)
            {
                return;
            }

            if (lastProbeResult == null || lastProbeResult.Status != OneNoteStatusKind.Ready)
            {
                MessageBox.Show(
                    this,
                    "开始前必须打开 OneNote 桌面版，并至少打开一个笔记本。\n\n请按界面提示确认连接状态后再试。",
                    "OneNote 尚未就绪",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
                return;
            }

            string exportPath = pathTextBox.Text.Trim();
            if (exportPath.Length == 0)
            {
                MessageBox.Show(this, "请先选择导出路径。", "缺少导出路径", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            try
            {
                exportPath = Path.GetFullPath(Environment.ExpandEnvironmentVariables(exportPath));
                Directory.CreateDirectory(exportPath);
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    this,
                    "导出路径不可用：\n" + ex.Message,
                    "路径错误",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
                return;
            }

            pathTextBox.Text = exportPath;
            if (!ConfirmExistingExport(exportPath))
            {
                return;
            }

            StartExport(exportPath);
        }

        private bool ConfirmExistingExport(string exportPath)
        {
            try
            {
                if (!Directory.Exists(exportPath))
                {
                    return true;
                }

                string[] entries = Directory.GetFileSystemEntries(exportPath);
                if (entries.Length == 0)
                {
                    return true;
                }

                string backupNotice = backupCheckBox.Checked
                    ? "已勾选转换前备份，将先复制当前目录。"
                    : "如需保留当前版本，请取消后勾选“转换前备份已有内容”。";
                string message =
                    "导出目录已有 " + entries.Length.ToString() + " 个项目。\n\n" +
                    "转换不会删除旧文件；同名笔记会生成带编号的新副本。\n" +
                    backupNotice + "\n\n是否继续？";
                return MessageBox.Show(
                    this,
                    message,
                    "确认导出",
                    MessageBoxButtons.YesNo,
                    MessageBoxIcon.Question,
                    MessageBoxDefaultButton.Button2) == DialogResult.Yes;
            }
            catch
            {
                return true;
            }
        }

        private void StartExport(string exportPath)
        {
            exporting = true;
            lastError = null;
            lastCompletionSummary = null;
            lastExportPath = exportPath;
            lastProgressValue = 0;
            lastProgressMaximum = 0;
            statusTimer.Stop();
            convertButton.Enabled = false;
            convertButton.Text = "正在转换...";
            detectButton.Enabled = false;
            browseButton.Enabled = false;
            pathTextBox.Enabled = false;
            backupCheckBox.Enabled = false;
            openAfterCheckBox.Enabled = false;
            openFolderButton.Enabled = false;
            progressBar.Style = ProgressBarStyle.Marquee;
            progressBar.MarqueeAnimationSpeed = 24;
            progressLabel.Text = "准备转换引擎...";
            SetStatus(OneNoteStatusKind.Busy, "正在转换", "正在读取笔记本和页面，请保持 OneNote 运行。");
            AppendLog("开始转换到：" + exportPath);

            try
            {
                exportTempDirectory = Path.Combine(
                    Path.GetTempPath(),
                    "OneNoteToObsidian",
                    Guid.NewGuid().ToString("N"));
                Directory.CreateDirectory(exportTempDirectory);

                string scriptPath = Path.Combine(exportTempDirectory, "Exporter.ps1");
                File.WriteAllText(scriptPath, OneNoteProbe.ReadEmbeddedScript(), new UTF8Encoding(true));

                ProcessStartInfo startInfo = new ProcessStartInfo();
                startInfo.FileName = Path.Combine(
                    Environment.SystemDirectory,
                    @"WindowsPowerShell\v1.0\powershell.exe");
                startInfo.Arguments = BuildPowerShellArguments(scriptPath, exportPath);
                startInfo.WorkingDirectory = exportTempDirectory;
                startInfo.UseShellExecute = false;
                startInfo.CreateNoWindow = true;
                startInfo.WindowStyle = ProcessWindowStyle.Hidden;
                startInfo.RedirectStandardInput = true;
                startInfo.RedirectStandardOutput = true;
                startInfo.RedirectStandardError = true;
                startInfo.StandardOutputEncoding = Encoding.UTF8;
                startInfo.StandardErrorEncoding = Encoding.UTF8;

                Process process = new Process();
                process.StartInfo = startInfo;
                process.EnableRaisingEvents = true;
                process.OutputDataReceived += delegate(object sender, DataReceivedEventArgs args)
                {
                    if (args.Data != null)
                    {
                        HandleProcessOutput(args.Data);
                    }
                };
                process.ErrorDataReceived += delegate(object sender, DataReceivedEventArgs args)
                {
                    if (args.Data != null)
                    {
                        HandleProcessError(args.Data);
                    }
                };
                process.Exited += delegate(object sender, EventArgs args)
                {
                    Process finishedProcess = (Process)sender;
                    int exitCode = -1;
                    try
                    {
                        exitCode = finishedProcess.ExitCode;
                    }
                    catch
                    {
                    }

                    ThreadPool.QueueUserWorkItem(delegate
                    {
                        Thread.Sleep(250);
                        PostToUi(delegate { FinishExport(exitCode); });
                    });
                };

                exportProcess = process;
                process.Start();
                process.BeginOutputReadLine();
                process.BeginErrorReadLine();
                process.StandardInput.Close();
            }
            catch (Exception ex)
            {
                lastError = ex.Message;
                HandleProcessError("无法启动转换引擎：" + ex.Message);
                try
                {
                    if (exportProcess != null && !exportProcess.HasExited)
                    {
                        exportProcess.Kill();
                    }
                }
                catch
                {
                }
                FinishExport(-1);
            }
        }

        private string BuildPowerShellArguments(string scriptPath, string exportPath)
        {
            StringBuilder builder = new StringBuilder();
            builder.Append("-NoProfile -ExecutionPolicy Bypass -File ");
            builder.Append(QuoteArgument(scriptPath));
            builder.Append(" -ExportDir ");
            builder.Append(QuoteArgument(exportPath));
            builder.Append(" -LargeFileMB 10 -Force -NonInteractive");
            if (backupCheckBox.Checked)
            {
                builder.Append(" -Backup");
            }
            return builder.ToString();
        }

        private static string QuoteArgument(string value)
        {
            return "\"" + value.Replace("\"", "\\\"") + "\"";
        }

        private void HandleProcessOutput(string line)
        {
            if (line.StartsWith("@@OTO|", StringComparison.Ordinal))
            {
                string[] parts = line.Split(new char[] { '|' }, 3);
                string eventName = parts.Length > 1 ? parts[1] : String.Empty;
                string eventValue = parts.Length > 2 ? parts[2] : String.Empty;
                PostToUi(delegate { HandleGuiEvent(eventName, eventValue); });
                return;
            }

            string clean = line.TrimEnd();
            if (clean.Length == 0)
            {
                return;
            }

            PostToUi(delegate { AppendLog(clean); });
        }

        private void HandleProcessError(string line)
        {
            string clean = (line ?? String.Empty).TrimEnd();
            if (clean.Length == 0)
            {
                return;
            }

            if (clean.StartsWith("@@OTO|", StringComparison.Ordinal))
            {
                HandleProcessOutput(clean);
                return;
            }

            PostToUi(delegate
            {
                AppendLog("错误：" + clean);
                lastError = clean;
            });
        }

        private void HandleGuiEvent(string eventName, string value)
        {
            if (String.Equals(eventName, "TOTAL", StringComparison.OrdinalIgnoreCase))
            {
                int total;
                if (Int32.TryParse(value, out total))
                {
                    lastProgressMaximum = Math.Max(1, total);
                    lastProgressValue = 0;
                    progressBar.Style = ProgressBarStyle.Blocks;
                    progressBar.Minimum = 0;
                    progressBar.Maximum = lastProgressMaximum;
                    progressBar.Value = 0;
                    progressLabel.Text = "0 / " + total.ToString();
                    AppendLog("待导出页面：" + total.ToString());
                }
            }
            else if (String.Equals(eventName, "PAGE", StringComparison.OrdinalIgnoreCase))
            {
                string[] parts = value.Split(new char[] { '|' }, 3);
                int current;
                int total;
                if (parts.Length >= 2 &&
                    Int32.TryParse(parts[0], out current) &&
                    Int32.TryParse(parts[1], out total))
                {
                    lastProgressMaximum = Math.Max(1, total);
                    lastProgressValue = Math.Max(0, Math.Min(current, lastProgressMaximum));
                    progressBar.Style = ProgressBarStyle.Blocks;
                    progressBar.Maximum = lastProgressMaximum;
                    progressBar.Value = lastProgressValue;
                    string pageName = parts.Length > 2 ? parts[2] : String.Empty;
                    progressLabel.Text = current.ToString() + " / " + total.ToString();
                    if (pageName.Length > 0 && (current == 1 || current == total || current % 20 == 0))
                    {
                        AppendLog("正在导出：" + pageName);
                    }
                }
            }
            else if (String.Equals(eventName, "NOTEBOOKS", StringComparison.OrdinalIgnoreCase))
            {
                AppendLog("转换引擎已连接 OneNote，读取到 " + value + " 个笔记本。");
            }
            else if (String.Equals(eventName, "ERROR", StringComparison.OrdinalIgnoreCase))
            {
                lastError = value;
                AppendLog("转换失败：" + value);
            }
            else if (String.Equals(eventName, "COMPLETE", StringComparison.OrdinalIgnoreCase))
            {
                lastProgressValue = lastProgressMaximum;
                if (lastProgressMaximum > 0)
                {
                    progressBar.Style = ProgressBarStyle.Blocks;
                    progressBar.Value = Math.Min(progressBar.Maximum, lastProgressValue);
                }
                progressLabel.Text = "100%";
                string[] parts = value.Split(new char[] { '|' }, 6);
                if (parts.Length >= 5)
                {
                    lastCompletionSummary =
                        "已导出 " + parts[0] + " 页，失败 " + parts[1] +
                        " 页，图片 " + parts[2] + " 个，附件 " + parts[3] +
                        " 个，用时 " + parts[4] + " 秒。";
                    AppendLog(lastCompletionSummary);
                }
            }
        }

        private void FinishExport(int exitCode)
        {
            if (!exporting)
            {
                return;
            }

            exporting = false;
            exportProcess = null;
            detectButton.Enabled = true;
            browseButton.Enabled = true;
            pathTextBox.Enabled = true;
            backupCheckBox.Enabled = true;
            openAfterCheckBox.Enabled = true;
            convertButton.Text = "一键转换为 Obsidian";
            progressBar.MarqueeAnimationSpeed = 0;

            bool succeeded = exitCode == 0 && String.IsNullOrEmpty(lastError);
            if (succeeded)
            {
                progressBar.Style = ProgressBarStyle.Blocks;
                progressBar.Maximum = Math.Max(1, lastProgressMaximum);
                progressBar.Value = progressBar.Maximum;
                progressLabel.Text = "100%";
                SetStatus(
                    OneNoteStatusKind.Ready,
                    "转换完成",
                    String.IsNullOrEmpty(lastCompletionSummary)
                        ? "导出已完成，Markdown 和附件位于所选目录。"
                        : lastCompletionSummary);
                AppendLog("转换完成。");
                if (openAfterCheckBox.Checked)
                {
                    OpenExportFolder();
                }
            }
            else
            {
                progressBar.Style = ProgressBarStyle.Blocks;
                progressLabel.Text = "转换未完成";
                SetStatus(
                    OneNoteStatusKind.Error,
                    "转换失败",
                    String.IsNullOrEmpty(lastError) ? "请查看运行日志中的错误信息。" : lastError);
                AppendLog("转换进程退出，代码：" + exitCode.ToString());
                MessageBox.Show(
                    this,
                    "转换未完成。\n\n" +
                    (String.IsNullOrEmpty(lastError) ? "请查看运行日志。" : lastError),
                    "转换失败",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
            }

            CleanupExportTempDirectory();
            UpdateActionState();
            UpdateOpenFolderButton();
            statusTimer.Start();
            BeginProbe(false);
        }

        private void AppendLog(string message)
        {
            if (logBox == null || String.IsNullOrEmpty(message))
            {
                return;
            }

            string clean = message.Trim();
            if (clean.Length == 0)
            {
                return;
            }

            if (logLineCount > 2500)
            {
                int removeUntil = logBox.GetFirstCharIndexFromLine(500);
                if (removeUntil > 0)
                {
                    logBox.Select(0, removeUntil);
                    logBox.SelectedText = String.Empty;
                    logLineCount -= 500;
                }
            }

            string line = "[" + DateTime.Now.ToString("HH:mm:ss") + "] " + clean + Environment.NewLine;
            logBox.AppendText(line);
            logLineCount++;
            logBox.SelectionStart = logBox.TextLength;
            logBox.ScrollToCaret();
        }

        private void PostToUi(Action action)
        {
            if (IsDisposed)
            {
                return;
            }

            try
            {
                if (InvokeRequired)
                {
                    BeginInvoke(action);
                }
                else
                {
                    action();
                }
            }
            catch
            {
            }
        }

        private void UpdateActionState()
        {
            bool ready = lastProbeResult != null && lastProbeResult.Status == OneNoteStatusKind.Ready;
            bool hasPath = pathTextBox != null && pathTextBox.Text.Trim().Length > 0;
            convertButton.Enabled = !exporting && ready && hasPath;
        }

        private void UpdateOpenFolderButton()
        {
            bool exists = false;
            try
            {
                exists = pathTextBox != null &&
                    pathTextBox.Text.Trim().Length > 0 &&
                    Directory.Exists(pathTextBox.Text.Trim());
            }
            catch
            {
            }
            openFolderButton.Enabled = exists && !exporting;
        }

        private void OpenExportFolder()
        {
            string path = lastExportPath;
            if (String.IsNullOrEmpty(path))
            {
                path = pathTextBox.Text.Trim();
            }

            try
            {
                if (!Directory.Exists(path))
                {
                    MessageBox.Show(this, "导出目录尚不存在。", "目录不存在", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
                Process.Start(new ProcessStartInfo("explorer.exe", QuoteArgument(path)) { UseShellExecute = true });
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "无法打开目录：\n" + ex.Message, "打开失败", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void CleanupExportTempDirectory()
        {
            if (String.IsNullOrEmpty(exportTempDirectory))
            {
                return;
            }

            try
            {
                if (Directory.Exists(exportTempDirectory))
                {
                    Directory.Delete(exportTempDirectory, true);
                }
            }
            catch
            {
            }
            exportTempDirectory = null;
        }

        private void MainFormClosing(object sender, FormClosingEventArgs e)
        {
            if (exporting)
            {
                DialogResult answer = MessageBox.Show(
                    this,
                    "转换仍在进行。现在关闭会中断导出并留下部分文件。\n\n确定关闭吗？",
                    "转换进行中",
                    MessageBoxButtons.YesNo,
                    MessageBoxIcon.Warning,
                    MessageBoxDefaultButton.Button2);
                if (answer != DialogResult.Yes)
                {
                    e.Cancel = true;
                    return;
                }

                try
                {
                    if (exportProcess != null && !exportProcess.HasExited)
                    {
                        exportProcess.Kill();
                    }
                }
                catch
                {
                }
            }

            statusTimer.Stop();
            SaveSettingsFromUi();
            CleanupExportTempDirectory();
        }
    }

    internal static class SelfTest
    {
        public static int Run(string reportPath)
        {
            StringBuilder report = new StringBuilder();
            int exitCode = 0;
            try
            {
                string script = OneNoteProbe.ReadEmbeddedScript();
                bool hasEmbeddedInterop = false;
                string[] resourceNames = Assembly.GetExecutingAssembly().GetManifestResourceNames();
                for (int i = 0; i < resourceNames.Length; i++)
                {
                    if (String.Equals(
                        resourceNames[i],
                        "OneNoteToObsidian.Microsoft.Office.Interop.OneNote.dll",
                        StringComparison.Ordinal))
                    {
                        hasEmbeddedInterop = true;
                        break;
                    }
                }
                report.AppendLine("embedded_script_length=" + script.Length.ToString());
                report.AppendLine("has_noninteractive=" + script.Contains("[switch]$NonInteractive").ToString());
                report.AppendLine("has_progress_marker=" + script.Contains("Write-GuiEvent").ToString());
                report.AppendLine("has_embedded_onenote_interop=" + hasEmbeddedInterop.ToString());
                if (script.Length < 10000 || !script.Contains("Write-GuiEvent") || !hasEmbeddedInterop)
                {
                    report.AppendLine("resource_check=FAILED");
                    exitCode = 2;
                }
                else
                {
                    report.AppendLine("resource_check=OK");
                }

                string tempScript = Path.Combine(Path.GetTempPath(), "OneNoteToObsidian-selftest.ps1");
                File.WriteAllText(tempScript, script, new UTF8Encoding(true));
                string expression =
                    "$null=[scriptblock]::Create([IO.File]::ReadAllText('" +
                    tempScript.Replace("'", "''") +
                    "')); Write-Output 'PARSE_OK'";
                ProcessStartInfo startInfo = new ProcessStartInfo(
                    Path.Combine(Environment.SystemDirectory, @"WindowsPowerShell\v1.0\powershell.exe"),
                    "-NoProfile -ExecutionPolicy Bypass -Command \"" + expression.Replace("\"", "\\\"") + "\"");
                startInfo.UseShellExecute = false;
                startInfo.CreateNoWindow = true;
                startInfo.RedirectStandardOutput = true;
                startInfo.RedirectStandardError = true;
                using (Process process = Process.Start(startInfo))
                {
                    string stdout = process.StandardOutput.ReadToEnd();
                    string stderr = process.StandardError.ReadToEnd();
                    process.WaitForExit();
                    report.AppendLine("syntax_stdout=" + stdout.Trim());
                    report.AppendLine("syntax_stderr=" + stderr.Trim());
                    report.AppendLine("syntax_exit_code=" + process.ExitCode.ToString());
                    if (process.ExitCode != 0 || stdout.IndexOf("PARSE_OK", StringComparison.Ordinal) < 0)
                    {
                        exitCode = 3;
                    }
                }
                try
                {
                    File.Delete(tempScript);
                }
                catch
                {
                }

                OneNoteProbeResult probe = OneNoteProbe.Probe();
                report.AppendLine("onenote_caption=" + probe.Caption);
                report.AppendLine("onenote_detail=" + probe.Detail);
                report.AppendLine("onenote_notebooks=" + probe.NotebookCount.ToString());
                report.AppendLine("onenote_processes=" + probe.ProcessCount.ToString());
                report.AppendLine("selftest_exit_code=" + exitCode.ToString());
            }
            catch (Exception ex)
            {
                report.AppendLine("selftest_exception=" + ex.ToString());
                exitCode = 1;
            }

            try
            {
                File.WriteAllText(reportPath, report.ToString(), new UTF8Encoding(false));
            }
            catch
            {
            }
            return exitCode;
        }
    }
}
