using Microsoft.SqlServer.Server;
using Microsoft.Win32;
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Navigation;
using System.Windows.Shapes;
using Forms = System.Windows.Forms;


namespace BBJLR.AutomationSuite.UI.Views
{
    /// <summary>
    /// Interaction logic for TestRunnerView.xaml
    /// </summary>
    public partial class TestRunnerView : UserControl
    {
        // Python script path relative to the EXE
        private const string PythonScriptRelativePath = @"Resources\Python\automationdesk_pid_runner.py";

        // NEW: simple config file (key=value) next to EXE
        private const string ConfigFileName = "automation_runner.config";

        public TestRunnerView()
        {
            InitializeComponent();

            // Load last-used paths, if any
            LoadConfig();
        }

        // ------------------------------------------------------
        // CONFIG PERSISTENCE (simple key=value file)
        // ------------------------------------------------------

        private string GetConfigFilePath()
        {
            return System.IO.Path.Combine(
                AppDomain.CurrentDomain.BaseDirectory,
                ConfigFileName);
        }

        private void LoadConfig()
        {
            try
            {
                string cfgPath = GetConfigFilePath();
                if (!File.Exists(cfgPath))
                    return;

                var dict = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                foreach (var rawLine in File.ReadAllLines(cfgPath))
                {
                    if (string.IsNullOrWhiteSpace(rawLine))
                        continue;

                    var line = rawLine.Trim();
                    if (line.StartsWith("#"))
                        continue;

                    int idx = line.IndexOf('=');
                    if (idx <= 0)
                        continue;

                    string key = line.Substring(0, idx).Trim();
                    string value = line.Substring(idx + 1).Trim();
                    dict[key] = value;
                }

                if (dict.TryGetValue("ExcelPath", out var excel))
                    ExcelPathTextBox.Text = excel;

                if (dict.TryGetValue("AutomationDeskProject", out var adProj))
                    AdProjectPathTextBox.Text = adProj;

                if (dict.TryGetValue("ReportsDir", out var reports))
                    ReportsDirTextBox.Text = reports;

                if (dict.TryGetValue("RunOutputRoot", out var runRoot))
                    RunOutputRootTextBox.Text = runRoot;

                if (dict.TryGetValue("LogsRoot", out var logsRoot))
                    LogsRootTextBox.Text = logsRoot;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("Failed to load config: " + ex);
                // Silent fail – user just sees empty/default fields
            }
        }

        private void SaveConfig()
        {
            try
            {
                var sb = new StringBuilder();
                sb.AppendLine("# AutomationDesk PID runner config");
                sb.AppendLine("# Simple key=value file. Edit with care.");
                sb.AppendLine("ExcelPath=" + (ExcelPathTextBox.Text ?? string.Empty));
                sb.AppendLine("AutomationDeskProject=" + (AdProjectPathTextBox.Text ?? string.Empty));
                sb.AppendLine("ReportsDir=" + (ReportsDirTextBox.Text ?? string.Empty));
                sb.AppendLine("RunOutputRoot=" + (RunOutputRootTextBox.Text ?? string.Empty));
                sb.AppendLine("LogsRoot=" + (LogsRootTextBox.Text ?? string.Empty));

                string cfgPath = GetConfigFilePath();
                File.WriteAllText(cfgPath, sb.ToString(), Encoding.UTF8);
            }
            catch (Exception ex)
            {
                Debug.WriteLine("Failed to save config: " + ex);
                // Silent fail – run still works, just won't remember values
            }
        }

        // ------------------- BROWSE BUTTONS -------------------

        private void BrowseExcel_Click(object sender, RoutedEventArgs e)
        {
            var dlg = new Forms.OpenFileDialog
            {
                Title = "Select Excel Test List",
                Filter = "Excel files (*.xlsx;*.xlsm)|*.xlsx;*.xlsm|All files (*.*)|*.*"
            };

            if (dlg.ShowDialog() == Forms.DialogResult.OK)
            {
                ExcelPathTextBox.Text = dlg.FileName;
                SaveConfig(); // <-- persist immediately
            }
        }

        private void BrowseAdProject_Click(object sender, RoutedEventArgs e)
        {
            var dlg = new Forms.OpenFileDialog
            {
                Title = "Select AutomationDesk Project (.adpx)",
                Filter = "AutomationDesk project (*.adpx)|*.adpx|All files (*.*)|*.*"
            };

            if (dlg.ShowDialog() == Forms.DialogResult.OK)
            {
                AdProjectPathTextBox.Text = dlg.FileName;
                SaveConfig();
            }
        }

        private void BrowseReportsDir_Click(object sender, RoutedEventArgs e)
        {
            string selected = BrowseFolder("Select AD reports directory", ReportsDirTextBox.Text);
            if (!string.IsNullOrEmpty(selected))
            {
                ReportsDirTextBox.Text = selected;
                SaveConfig();
            }
        }


        private void BrowseRunOutputRoot_Click(object sender, RoutedEventArgs e)
        {
            string selected = BrowseFolder("Select run output root", RunOutputRootTextBox.Text);
            if (!string.IsNullOrEmpty(selected))
            {
                RunOutputRootTextBox.Text = selected;
                SaveConfig();
            }
        }

        private void BrowseLogsRoot_Click(object sender, RoutedEventArgs e)
        {
            string selected = BrowseFolder("Select INCA / Wireshark logs root", LogsRootTextBox.Text);
            if (!string.IsNullOrEmpty(selected))
            {
                LogsRootTextBox.Text = selected;
                SaveConfig();
            }
        }

        private string BrowseFolder(string description, string initialPath)
        {
            using (var dlg = new Forms.FolderBrowserDialog())
            {
                dlg.Description = description;
                if (!string.IsNullOrWhiteSpace(initialPath))
                    dlg.SelectedPath = initialPath;

                return dlg.ShowDialog() == Forms.DialogResult.OK
                    ? dlg.SelectedPath
                    : string.Empty;
            }
        }

        // ------------------------------------------------------
        // PYTHON RESOLUTION
        // ------------------------------------------------------

        /// <summary>
        /// Try to find a Python executable:
        /// 1) env var BB_PYTHON_PATH
        /// 2) 'py', 'python', 'python3' on PATH
        /// Returns null if nothing works.
        /// </summary>
        private string ResolvePythonExecutable()
        {
            // 1) Explicit override via environment variable, e.g.
            //    BB_PYTHON_PATH = C:\Python39\python.exe
            var fromEnv = Environment.GetEnvironmentVariable("BB_PYTHON_PATH");
            if (!string.IsNullOrWhiteSpace(fromEnv) && File.Exists(fromEnv))
                return fromEnv;

            // 2) Try common commands on PATH
            string[] candidates = { "py", "python", "python3" };

            foreach (var cmd in candidates)
            {
                try
                {
                    var psi = new ProcessStartInfo
                    {
                        FileName = cmd,
                        Arguments = "--version",
                        UseShellExecute = false,
                        RedirectStandardOutput = true,
                        RedirectStandardError = true,
                        CreateNoWindow = true
                    };

                    using (var proc = Process.Start(psi))
                    {
                        if (proc == null)
                            continue;

                        if (proc.WaitForExit(3000)) // wait up to 3s
                        {
                            // If it exited normally, we assume this command works
                            if (proc.ExitCode == 0)
                                return cmd;
                        }
                    }
                }
                catch
                {
                    // ignore and try next
                }
            }

            return null;
        }

        // ------------------- START RUN -------------------

        private async void StartRunButton_Click(object sender, RoutedEventArgs e)
        {
            // Resolve script path relative to the EXE
            string scriptPath = System.IO.Path.Combine(
                AppDomain.CurrentDomain.BaseDirectory,
                PythonScriptRelativePath);

            if (!File.Exists(scriptPath))
            {
                MessageBox.Show(
                    $"Python script not found:\n{scriptPath}\n\n" +
                    "Make sure the .py file is included as Content and copied to the output folder.",
                    "Script missing",
                    MessageBoxButton.OK,
                    MessageBoxImage.Error);
                return;
            }

            string pythonExe = ResolvePythonExecutable();
            if (pythonExe == null)
            {
                MessageBox.Show(
                    "Python 3 was not found.\n\n" +
                    "Install Python 3 and ensure either:\n" +
                    "  • 'py' or 'python' is on the PATH, OR\n" +
                    "  • Set environment variable BB_PYTHON_PATH to the full path of python.exe.",
                    "Python not found",
                    MessageBoxButton.OK,
                    MessageBoxImage.Error);
                return;
            }

            // Save current settings so they persist across sessions
            SaveConfig();

            StartRunButton.IsEnabled = false;
            StatusTextBlock.Text = "Starting PID run via Python…";

            try
            {
                var argsBuilder = new StringBuilder();

                // First argument is our bundled script
                argsBuilder.Append($"\"{scriptPath}\" ");

                // Then pass configuration values as flags
                argsBuilder.Append($"--excel \"{ExcelPathTextBox.Text}\" ");
                argsBuilder.Append($"--ad-project \"{AdProjectPathTextBox.Text}\" ");
                argsBuilder.Append($"--ad-reports \"{ReportsDirTextBox.Text}\" ");
                argsBuilder.Append($"--run-root \"{RunOutputRootTextBox.Text}\" ");
                argsBuilder.Append($"--logs-root \"{LogsRootTextBox.Text}\" ");

                var psi = new ProcessStartInfo
                {
                    FileName = pythonExe,           // "py", "python" or full path
                    Arguments = argsBuilder.ToString(),
                    UseShellExecute = false,
                    RedirectStandardOutput = true,
                    RedirectStandardError = true,
                    CreateNoWindow = true
                };

                var process = new Process
                {
                    StartInfo = psi,
                    EnableRaisingEvents = true
                };

                // live status from Python stdout
                process.OutputDataReceived += (s, ea) =>
                {
                    if (!string.IsNullOrEmpty(ea.Data))
                    {
                        Dispatcher.Invoke(() =>
                        {
                            StatusTextBlock.Text = ea.Data;
                        });
                    }
                };

                process.ErrorDataReceived += (s, ea) =>
                {
                    if (!string.IsNullOrEmpty(ea.Data))
                    {
                        Dispatcher.Invoke(() =>
                        {
                            StatusTextBlock.Text = "ERROR: " + ea.Data;
                        });
                    }
                };

                process.Start();
                process.BeginOutputReadLine();
                process.BeginErrorReadLine();

                await Task.Run(() => process.WaitForExit());

                Dispatcher.Invoke(() =>
                {
                    StatusTextBlock.Text = $"Run finished. Exit code {process.ExitCode}.";
                });
            }
            catch (Exception ex)
            {
                StatusTextBlock.Text = "Run failed: " + ex.Message;
            }
            finally
            {
                StartRunButton.IsEnabled = true;
            }
        }
    }
}
