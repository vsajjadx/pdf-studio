using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Windows.Forms;
using Microsoft.Win32;

internal static class PdfStudioSetup
{
    private delegate bool EnumCallback(IntPtr hwnd, IntPtr param);
    [DllImport("user32.dll")] private static extern bool EnumWindows(EnumCallback callback, IntPtr param);
    [DllImport("user32.dll")] private static extern uint GetWindowThreadProcessId(IntPtr hwnd, out uint pid);
    [DllImport("user32.dll", CharSet=CharSet.Unicode)] private static extern int GetWindowText(IntPtr hwnd, StringBuilder text, int length);
    [DllImport("user32.dll")] private static extern bool IsWindowVisible(IntPtr hwnd);
    [DllImport("user32.dll")] private static extern bool IsWindowEnabled(IntPtr hwnd);
    [DllImport("user32.dll")] private static extern IntPtr GetWindow(IntPtr hwnd, uint flag);
    [DllImport("user32.dll", SetLastError=true)] private static extern IntPtr SendMessageTimeout(IntPtr hwnd, uint msg, UIntPtr w, IntPtr l, uint flags, uint timeout, out UIntPtr result);
    [DllImport("user32.dll")] private static extern bool PostThreadMessage(uint tid, uint msg, UIntPtr w, IntPtr l);

    [DllImport("user32.dll")] private static extern bool ShowWindowAsync(IntPtr hwnd, int cmd);

    private static List<IntPtr> Windows(int pid)
    {
        List<IntPtr> windows = new List<IntPtr>();
        EnumWindows(delegate(IntPtr h, IntPtr unused) {
            uint owner;
            GetWindowThreadProcessId(h, out owner);
            if (owner == pid) windows.Add(h);
            return true;
        }, IntPtr.Zero);
        return windows;
    }

    private static string Title(IntPtr h)
    {
        var title = new StringBuilder(512);
        GetWindowText(h, title, title.Capacity);
        return title.ToString();
    }

    private static bool IsOurApplication(Process p)
    {
        string path = p.MainModule.FileName;
        string folder = Path.GetDirectoryName(path);
        string local = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
        if (String.Equals(path, Path.Combine(local, @"Programs\PDF Studio\PDFStudio.exe"), StringComparison.OrdinalIgnoreCase)) return true;
        using (var key = Registry.CurrentUser.OpenSubKey(@"Software\Classes\PDFStudio.pdf\shell\open\command")) {
            string cmd = key == null ? "" : Convert.ToString(key.GetValue(""));
            if (cmd.StartsWith("\"" + path + "\"", StringComparison.OrdinalIgnoreCase)) return true;
        }
        return Directory.Exists(Path.Combine(folder, @"_internal\PyQt6")) && Directory.Exists(Path.Combine(folder, @"_internal\pymupdf"));
    }

    public static void CloseRunningCopies()
    {
        int session = Process.GetCurrentProcess().SessionId;
        foreach (Process p in Process.GetProcessesByName("PDFStudio"))
        using (p) {
            if (p.HasExited || p.SessionId != session) continue;
            try {
                if (!IsOurApplication(p)) continue;
                IntPtr main = IntPtr.Zero;
                foreach (IntPtr h in Windows(p.Id)) {
                    string title = Title(h);
                    if (GetWindow(h, 4) == IntPtr.Zero && (title == "PDF Studio" || title.EndsWith(" - PDF Studio"))) {
                        main = h;
                        break;
                    }
                }
                if (main == IntPtr.Zero) {
                    // A --background launch creates only the Qt tray window until a document is opened.
                    IntPtr tray = Windows(p.Id).Find(h => Title(h) == "QTrayIconMessageWindow");
                    if (tray != IntPtr.Zero && !Windows(p.Id).Exists(h => IsWindowVisible(h) && Title(h).Length > 0)) {
                        uint trayPid;
                        PostThreadMessage(GetWindowThreadProcessId(tray, out trayPid), 0x12, UIntPtr.Zero, IntPtr.Zero);
                        if (p.WaitForExit(3000)) continue;
                    }
                    throw new InvalidOperationException("PDF Studio is starting or busy. Please run Setup again.");
                }
                if (!IsWindowEnabled(main))
                    throw new InvalidOperationException("Finish the open PDF Studio dialog, then run Setup again.");
                if (!IsWindowVisible(main)) {
                    ShowWindowAsync(main, 5);
                    for (int i = 0; i < 50 && !IsWindowVisible(main); i++) Thread.Sleep(20);
                    if (!IsWindowVisible(main)) throw new InvalidOperationException("Could not activate PDF Studio to close its documents.");
                }
                uint pid;
                uint thread = GetWindowThreadProcessId(main, out pid);
                UIntPtr result;
                // The old application asks to save each dirty tab inside its close event.
                if (SendMessageTimeout(main, 0x10, UIntPtr.Zero, IntPtr.Zero, 2, 300000, out result) == IntPtr.Zero && !p.HasExited)
                    throw new InvalidOperationException("PDF Studio did not finish closing. Setup has stopped.");
                if (p.WaitForExit(600)) continue;
                if (Title(main).StartsWith("*") || IsWindowVisible(main) || Windows(p.Id).Exists(h => IsWindowVisible(h) && Title(h).Length > 0))
                    throw new InvalidOperationException("PDF Studio is still open. Your update was cancelled.");
                // A tray instance stays alive after the document window has accepted Close.
                PostThreadMessage(thread, 0x12, UIntPtr.Zero, IntPtr.Zero);
                if (!p.WaitForExit(3000)) {
                    if (IsWindowVisible(main) || Windows(p.Id).Exists(h => IsWindowVisible(h) && Title(h).Length > 0))
                        throw new InvalidOperationException("PDF Studio reopened. Run Setup again when ready.");
                    p.Kill();
                    if (!p.WaitForExit(5000)) throw new IOException("Could not release the running PDF Studio files.");
                }
            } catch (InvalidOperationException) {
                if (!p.HasExited) throw;
            }
        }
    }

    [STAThread]
    public static int Main()
    {
        Application.EnableVisualStyles();
        const string title = "PDF Studio 1.1.1 Setup";
        if (MessageBox.Show("Install or update PDF Studio for this Windows account?\n\nSetup will close PDF Studio first. If you have unsaved documents, the app will ask you to save them.",title,MessageBoxButtons.OKCancel,MessageBoxIcon.Information) != DialogResult.OK) return 1602;
        string folder = Path.Combine(Path.GetTempPath(), "PDFStudioSetup-" + Guid.NewGuid().ToString("N"));
        string msi = Path.Combine(folder,"PDFStudio.msi");
        string log = Path.Combine(Path.GetTempPath(),"PDFStudio-Setup-" + Guid.NewGuid().ToString("N") + ".log");
        try {
            Directory.CreateDirectory(folder);
            using (Stream input = Assembly.GetExecutingAssembly().GetManifestResourceStream("PDFStudio.msi"))
            using (var file = new FileStream(msi,FileMode.CreateNew,FileAccess.Write,FileShare.None)) input.CopyTo(file);
            CloseRunningCopies();
            var info = new ProcessStartInfo(Path.Combine(Environment.SystemDirectory,"msiexec.exe"),
                "/i \"" + msi + "\" /passive /norestart /L*v \"" + log + "\"");
            info.UseShellExecute = false;
            using (var process = Process.Start(info)) {
                process.WaitForExit();
                int code = process.ExitCode;
                if (code != 0 && code != 3010) throw new IOException("Windows Installer returned " + code + ".\n\nLog: " + log);
                MessageBox.Show(code == 3010 ? "PDF Studio was updated. Restart Windows to finish." : "PDF Studio is installed. Open it from the Start menu.",title);
                return code;
            }
        } catch (Exception e) {
            MessageBox.Show(e.Message,title,MessageBoxButtons.OK,MessageBoxIcon.Warning);
            return 1;
        } finally {
            try { File.Delete(msi); Directory.Delete(folder); } catch (IOException) {} catch (UnauthorizedAccessException) {}
        }
    }
}
