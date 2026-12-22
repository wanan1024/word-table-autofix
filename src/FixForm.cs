using System;
using System.Drawing;
using System.IO;
using System.Windows.Forms;
using System.Diagnostics;
using System.Threading;

public class FixForm : Form
{
    private string ps1Path;
    private string selectedFile = "";
    private string lastOut = "";

    private Label lblTitle;
    private Label lblSub;
    private Panel dropPanel;
    private Label lblDropText;
    private Label lblFile;
    private Label lblOut;
    private Label lblStatus;
    private Label lblFooter;
    private Button btnPick;
    private Button btnRun;
    private Button btnOpenOut;
    private Button btnOpenDir;
    private ProgressBar pb;

    public FixForm()
    {
        ps1Path = Path.Combine(Application.StartupPath, "fix_tables.ps1");

        Text = "实验报告修整";
        ClientSize = new Size(620, 470);
        FormBorderStyle = FormBorderStyle.FixedSingle;
        MaximizeBox = false;
        StartPosition = FormStartPosition.CenterScreen;
        Font = new Font("Microsoft YaHei", 9F);
        BackColor = Color.FromArgb(248, 249, 251);

        lblTitle = new Label();
        lblTitle.Text = "实验报告修整";
        lblTitle.Font = new Font("Microsoft YaHei", 15F, FontStyle.Bold);
        lblTitle.ForeColor = Color.FromArgb(32, 40, 56);
        lblTitle.Location = new Point(20, 16);
        lblTitle.AutoSize = true;
        Controls.Add(lblTitle);

        lblSub = new Label();
        lblSub.Text = "拖进 Word 文件，清除强制分页造成的空白并优化表格、截图与代码排版，另存新文件。";
        lblSub.ForeColor = Color.FromArgb(110, 118, 132);
        lblSub.Location = new Point(22, 50);
        lblSub.AutoSize = true;
        Controls.Add(lblSub);

        dropPanel = new Panel();
        dropPanel.Location = new Point(20, 80);
        dropPanel.Size = new Size(580, 90);
        dropPanel.BackColor = Color.White;
        dropPanel.BorderStyle = BorderStyle.FixedSingle;
        dropPanel.AllowDrop = true;
        dropPanel.Cursor = Cursors.Hand;
        dropPanel.DragEnter += new DragEventHandler(DropPanel_DragEnter);
        dropPanel.DragDrop += new DragEventHandler(DropPanel_DragDrop);
        dropPanel.DragLeave += new EventHandler(DropPanel_DragLeave);
        dropPanel.Click += new EventHandler(delegate { PickFile(); });
        Controls.Add(dropPanel);

        lblDropText = new Label();
        lblDropText.Dock = DockStyle.Fill;
        lblDropText.TextAlign = ContentAlignment.MiddleCenter;
        lblDropText.Text = "把文件拖到这里\r\n或者点这里选择文件";
        lblDropText.Font = new Font("Microsoft YaHei", 10F);
        lblDropText.ForeColor = Color.FromArgb(140, 148, 160);
        lblDropText.AllowDrop = true;
        lblDropText.Cursor = Cursors.Hand;
        lblDropText.DragEnter += new DragEventHandler(DropPanel_DragEnter);
        lblDropText.DragDrop += new DragEventHandler(DropPanel_DragDrop);
        lblDropText.DragLeave += new EventHandler(DropPanel_DragLeave);
        lblDropText.Click += new EventHandler(delegate { PickFile(); });
        dropPanel.Controls.Add(lblDropText);

        lblFile = new Label();
        lblFile.Text = "已选文件：（还没有）";
        lblFile.ForeColor = Color.FromArgb(150, 156, 168);
        lblFile.Location = new Point(20, 180);
        lblFile.Size = new Size(580, 18);
        lblFile.AutoEllipsis = true;
        Controls.Add(lblFile);

        btnPick = new Button();
        btnPick.Text = "选择文件…";
        btnPick.Location = new Point(20, 206);
        btnPick.Size = new Size(118, 32);
        btnPick.FlatStyle = FlatStyle.System;
        btnPick.Click += new EventHandler(delegate { PickFile(); });
        Controls.Add(btnPick);

        btnRun = new Button();
        btnRun.Text = "开始处理";
        btnRun.Location = new Point(148, 206);
        btnRun.Size = new Size(118, 32);
        btnRun.FlatStyle = FlatStyle.System;
        btnRun.Enabled = false;
        btnRun.Click += new EventHandler(delegate { DoFix(); });
        Controls.Add(btnRun);

        lblOut = new Label();
        lblOut.Text = "产出：处理时在同目录生成「原名_已修」，原文件随后进回收站。";
        lblOut.ForeColor = Color.FromArgb(110, 118, 132);
        lblOut.Location = new Point(20, 250);
        lblOut.Size = new Size(580, 18);
        lblOut.AutoEllipsis = true;
        Controls.Add(lblOut);

        lblStatus = new Label();
        lblStatus.Text = "";
        lblStatus.Font = new Font("Microsoft YaHei", 10F, FontStyle.Bold);
        lblStatus.Location = new Point(20, 282);
        lblStatus.Size = new Size(580, 36);
        lblStatus.AutoEllipsis = true;
        Controls.Add(lblStatus);

        pb = new ProgressBar();
        pb.Location = new Point(20, 322);
        pb.Size = new Size(578, 8);
        pb.Style = ProgressBarStyle.Marquee;
        pb.MarqueeAnimationSpeed = 30;
        pb.Visible = false;
        Controls.Add(pb);

        btnOpenOut = new Button();
        btnOpenOut.Text = "打开产出文件";
        btnOpenOut.Location = new Point(20, 352);
        btnOpenOut.Size = new Size(120, 32);
        btnOpenOut.FlatStyle = FlatStyle.System;
        btnOpenOut.Enabled = false;
        btnOpenOut.Click += new EventHandler(delegate { OpenOut(); });
        Controls.Add(btnOpenOut);

        btnOpenDir = new Button();
        btnOpenDir.Text = "打开所在文件夹";
        btnOpenDir.Location = new Point(150, 352);
        btnOpenDir.Size = new Size(120, 32);
        btnOpenDir.FlatStyle = FlatStyle.System;
        btnOpenDir.Enabled = false;
        btnOpenDir.Click += new EventHandler(delegate { OpenDir(); });
        Controls.Add(btnOpenDir);

        lblFooter = new Label();
        lblFooter.Text = "清除表格内强制分页、多余空段和残留空文本框，实验结果文本框自动移回表格。\r\n" +
                         "竖排标签行不会在页尾被拆坏；图片等比缩放不裁切，代码单倍行距。";
        lblFooter.ForeColor = Color.FromArgb(130, 138, 150);
        lblFooter.Location = new Point(20, 400);
        lblFooter.Size = new Size(580, 40);
        Controls.Add(lblFooter);
    }

    private bool IsWordFile(string path)
    {
        if (string.IsNullOrEmpty(path)) return false;
        string ext = Path.GetExtension(path).ToLowerInvariant();
        return ext == ".doc" || ext == ".docx" || ext == ".docm" || ext == ".rtf" || ext == ".wps";
    }

    private void PickFile()
    {
        OpenFileDialog ofd = new OpenFileDialog();
        ofd.Title = "选择 Word 文档";
        ofd.Filter = "Word 文档|*.doc;*.docx;*.docm;*.rtf;*.wps|所有文件|*.*";
        if (ofd.ShowDialog(this) == DialogResult.OK) SetFile(ofd.FileName);
    }

    private string MakeOut(string src)
    {
        string dir = Path.GetDirectoryName(src);
        string name = Path.GetFileNameWithoutExtension(src);
        string ext = Path.GetExtension(src);
        string p = Path.Combine(dir, name + "_已修" + ext);
        int i = 2;
        while (File.Exists(p))
        {
            p = Path.Combine(dir, name + "_已修(" + i + ")" + ext);
            i++;
        }
        return p;
    }

    private void SetFile(string path)
    {
        if (!IsWordFile(path))
        {
            MessageBox.Show(this, "只支持 Word 文档：.doc .docx .docm .rtf .wps", "格式不支持",
                MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }
        if (!File.Exists(path))
        {
            MessageBox.Show(this, "这个文件不存在了。", "找不到文件", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }
        selectedFile = path;
        lblFile.Text = "已选文件：" + path;
        lblFile.ForeColor = Color.FromArgb(32, 40, 56);
        lblOut.Text = "产出：同目录下的 " + Path.GetFileName(MakeOut(path));
        lblStatus.Text = "";
        pb.Visible = false;
        lastOut = "";
        btnOpenOut.Enabled = false;
        btnOpenDir.Enabled = false;
        btnRun.Enabled = true;
    }

    private void DropPanel_DragEnter(object sender, DragEventArgs e)
    {
        string[] files = null;
        if (e.Data.GetDataPresent(DataFormats.FileDrop))
            files = (string[])e.Data.GetData(DataFormats.FileDrop);
        if (files != null && files.Length > 0 && IsWordFile(files[0]))
        {
            e.Effect = DragDropEffects.Copy;
            lblDropText.ForeColor = Color.FromArgb(37, 99, 235);
            lblDropText.Text = "松手就处理：\r\n" + Path.GetFileName(files[0]);
        }
        else
        {
            e.Effect = DragDropEffects.None;
        }
    }

    private void DropPanel_DragLeave(object sender, EventArgs e)
    {
        ResetDropText();
    }

    private void ResetDropText()
    {
        lblDropText.Text = "把文件拖到这里\r\n或者点这里选择文件";
        lblDropText.ForeColor = Color.FromArgb(140, 148, 160);
    }

    private void DropPanel_DragDrop(object sender, DragEventArgs e)
    {
        string[] files = (string[])e.Data.GetData(DataFormats.FileDrop);
        ResetDropText();
        if (files != null && files.Length > 0) SetFile(files[0]);
    }

    private void DoFix()
    {
        if (string.IsNullOrEmpty(selectedFile) || !File.Exists(selectedFile)) return;
        if (!File.Exists(ps1Path))
        {
            MessageBox.Show(this, "缺少处理脚本：\r\n" + ps1Path + "\r\n\r\n请把 fix_tables.ps1 放回程序所在目录。",
                "程序不完整", MessageBoxButtons.OK, MessageBoxIcon.Error);
            return;
        }

        string src = selectedFile;
        string outp = MakeOut(src);

        btnRun.Enabled = false;
        btnPick.Enabled = false;
        dropPanel.AllowDrop = false;
        lblDropText.AllowDrop = false;
        pb.Visible = true;
        lblStatus.ForeColor = Color.FromArgb(37, 99, 235);
        lblStatus.Text = "正在处理…";
        lblOut.Text = "产出：" + outp;

        Thread t = new Thread(new ThreadStart(delegate { Work(src, outp); }));
        t.IsBackground = true;
        t.Start();
    }

    private void Work(string src, string outp)
    {
        int code = -1;
        string err = "";
        try
        {
            ProcessStartInfo psi = new ProcessStartInfo();
            psi.FileName = @"C:\Windows\System32\WindowsPowerShell\v1.0\powershell.exe";
            psi.Arguments = "-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File \"" + ps1Path +
                            "\" -Source \"" + src + "\" -Out \"" + outp + "\"";
            psi.UseShellExecute = false;
            psi.CreateNoWindow = true;
            psi.RedirectStandardOutput = true;
            psi.RedirectStandardError = true;
            Process p = Process.Start(psi);
            p.StandardOutput.ReadToEnd();
            p.StandardError.ReadToEnd();
            if (!p.WaitForExit(150000))
            {
                try { p.Kill(); } catch { }
                err = "超时，已中止";
            }
            else
            {
                code = p.ExitCode;
            }
        }
        catch (Exception ex)
        {
            err = ex.Message;
        }

        bool ok = (code == 0) && File.Exists(outp);
        this.Invoke((MethodInvoker)delegate { ShowResult(src, outp, code, err, ok); });
    }

    private void ShowResult(string src, string outp, int code, string err, bool ok)
    {
        pb.Visible = false;
        dropPanel.AllowDrop = true;
        lblDropText.AllowDrop = true;
        btnPick.Enabled = true;
        btnRun.Enabled = true;

        if (ok)
        {
            lastOut = outp;
            lblStatus.ForeColor = Color.FromArgb(22, 150, 95);
            lblStatus.Text = "完成。产出：" + Path.GetFileName(outp) + "（原文件已进回收站）";
            btnOpenOut.Enabled = true;
            btnOpenDir.Enabled = true;
            lblFile.Text = "已选文件：（已处理，原文件在回收站）";
            lblFile.ForeColor = Color.FromArgb(140, 148, 160);
            selectedFile = "";
            btnRun.Enabled = false;
        }
        else if (code == 4)
        {
            lblStatus.ForeColor = Color.FromArgb(200, 120, 30);
            lblStatus.Text = "原文件正被 WPS 打开着，请先关掉那个文档再试。";
        }
        else if (code == 2)
        {
            lblStatus.ForeColor = Color.FromArgb(200, 60, 60);
            lblStatus.Text = "处理失败，原文件没动。详情见程序目录的 log.txt。";
        }
        else
        {
            lblStatus.ForeColor = Color.FromArgb(200, 60, 60);
            lblStatus.Text = "没处理成功" + (string.IsNullOrEmpty(err) ? "，详情见 log.txt。" : "：" + err);
        }
    }

    private void OpenOut()
    {
        if (string.IsNullOrEmpty(lastOut) || !File.Exists(lastOut)) return;
        try { Process.Start(new ProcessStartInfo(lastOut) { UseShellExecute = true }); } catch { }
    }

    private void OpenDir()
    {
        string dir = string.IsNullOrEmpty(lastOut) ? "" : Path.GetDirectoryName(lastOut);
        if (string.IsNullOrEmpty(dir) || !Directory.Exists(dir))
        {
            if (!string.IsNullOrEmpty(selectedFile)) dir = Path.GetDirectoryName(selectedFile);
        }
        if (!string.IsNullOrEmpty(dir) && Directory.Exists(dir))
        {
            try { Process.Start(new ProcessStartInfo(dir) { UseShellExecute = true }); } catch { }
        }
    }
}

public class Program
{
    [STAThread]
    public static void Main()
    {
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);
        Application.Run(new FixForm());
    }
}
