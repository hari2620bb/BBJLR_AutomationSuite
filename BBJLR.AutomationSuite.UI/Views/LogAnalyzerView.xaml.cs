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

namespace BBJLR.AutomationSuite.UI.Views
{
    /// <summary>
    /// Interaction logic for LogAnalyzerView.xaml
    /// </summary>
    public partial class LogAnalyzerView : UserControl
    {
        private const string ConfigFileName = "automation_runner.config";

        // PID -> list of runs with logs
        private readonly Dictionary<string, List<PidRunLogsEntry>> _pidToRuns =
            new Dictionary<string, List<PidRunLogsEntry>>(StringComparer.OrdinalIgnoreCase);

        public LogAnalyzerView()
        {
            InitializeComponent();
            LoadDefaultRunRootFromConfig();
            RefreshTree();
        }

        // ---------------- CONFIG LOADING ----------------

        private string GetConfigFilePath()
        {
            return System.IO.Path.Combine(AppDomain.CurrentDomain.BaseDirectory, ConfigFileName);
        }

        private void LoadDefaultRunRootFromConfig()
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

                if (dict.TryGetValue("RunOutputRoot", out var runRoot) &&
                    !string.IsNullOrWhiteSpace(runRoot))
                {
                    RunRootTextBox.Text = runRoot;
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("LogAnalyzer: failed to load config: " + ex);
            }
        }

        // ---------------- BROWSE + REFRESH ----------------

        private void BrowseRunRoot_Click(object sender, RoutedEventArgs e)
        {
            using (var dlg = new System.Windows.Forms.FolderBrowserDialog())
            {
                dlg.Description = "Select Run Output Root (where RUN_xx_ddMMyyyy folders are created)";

                if (!string.IsNullOrWhiteSpace(RunRootTextBox.Text) &&
                    Directory.Exists(RunRootTextBox.Text))
                {
                    dlg.SelectedPath = RunRootTextBox.Text;
                }

                if (dlg.ShowDialog() == System.Windows.Forms.DialogResult.OK)
                {
                    RunRootTextBox.Text = dlg.SelectedPath;
                    RefreshTree();
                }
            }
        }

        private void RefreshButton_Click(object sender, RoutedEventArgs e)
        {
            RefreshTree();
        }

        // ---------------- MODEL BUILD ----------------

        private void RefreshTree()
        {
            _pidToRuns.Clear();
            PidList.ItemsSource = null;
            RunList.ItemsSource = null;

            string root = RunRootTextBox.Text?.Trim() ?? string.Empty;
            if (string.IsNullOrWhiteSpace(root) || !Directory.Exists(root))
            {
                InfoTextBlock.Text = "Run root not set or does not exist. Browse to the same 'Run Output Root' used in the Test Runner.";
                return;
            }

            try
            {
                var runDirs = Directory.GetDirectories(root, "RUN_*", SearchOption.TopDirectoryOnly)
                                       .OrderBy(d => d)
                                       .ToList();

                foreach (var runDir in runDirs)
                {
                    string runName = System.IO.Path.GetFileName(runDir); // e.g. RUN_01_04122025

                    var pidDirs = Directory.GetDirectories(runDir, "*", SearchOption.TopDirectoryOnly)
                                           .OrderBy(d => d);

                    foreach (var pidDir in pidDirs)
                    {
                        string pidName = System.IO.Path.GetFileName(pidDir);
                        string logsFolder = System.IO.Path.Combine(pidDir, "logs");
                        bool logsFolderExists = Directory.Exists(logsFolder);

                        string primaryLog = string.Empty;
                        if (logsFolderExists)
                        {
                            // prefer .log but keep generic if needed
                            var logFiles = Directory.GetFiles(logsFolder, "*.log", SearchOption.TopDirectoryOnly);
                            if (logFiles.Length == 0)
                            {
                                // fallback: any file
                                logFiles = Directory.GetFiles(logsFolder, "*.*", SearchOption.TopDirectoryOnly);
                            }

                            if (logFiles.Length > 0)
                            {
                                primaryLog = logFiles
                                    .OrderByDescending(File.GetLastWriteTime)
                                    .First();
                            }
                        }

                        var entry = new PidRunLogsEntry
                        {
                            RunName = runName,
                            LogsFolder = logsFolderExists ? logsFolder : string.Empty,
                            PrimaryLogFilePath = primaryLog
                        };

                        if (!_pidToRuns.TryGetValue(pidName, out var list))
                        {
                            list = new List<PidRunLogsEntry>();
                            _pidToRuns[pidName] = list;
                        }
                        list.Add(entry);
                    }
                }

                if (_pidToRuns.Count == 0)
                {
                    InfoTextBlock.Text = "No RUN_* folders or PID/logs found under the selected Run Output Root.";
                }
                else
                {
                    InfoTextBlock.Text = "Select a PID, then a RUN, then click 'OPEN LOGS' to open the logs folder or main log file.";
                }

                // Bind PID list
                var pidNames = _pidToRuns.Keys.OrderBy(k => k).ToList();
                PidList.ItemsSource = pidNames;
            }
            catch (Exception ex)
            {
                InfoTextBlock.Text = "Error while scanning logs: " + ex.Message;
                Debug.WriteLine("LogAnalyzer: RefreshTree failed: " + ex);
            }
        }

        // ---------------- SELECTION HANDLERS ----------------

        private void PidList_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            RunList.ItemsSource = null;

            if (PidList.SelectedItem == null)
                return;

            string pidName = PidList.SelectedItem.ToString();
            if (!_pidToRuns.TryGetValue(pidName, out var entries))
                return;

            // sort runs by name
            RunList.ItemsSource = entries.OrderBy(x => x.RunName).ToList();
        }

        private void OpenLogsButton_Click(object sender, RoutedEventArgs e)
        {
            // C# 7.3-friendly type check
            var entry = RunList.SelectedItem as PidRunLogsEntry;
            if (entry == null)
            {
                MessageBox.Show(
                    "Select a RUN from the list before opening logs.",
                    "No run selected",
                    MessageBoxButton.OK,
                    MessageBoxImage.Information);
                return;
            }

            string target = null;

            if (!string.IsNullOrWhiteSpace(entry.PrimaryLogFilePath) &&
                File.Exists(entry.PrimaryLogFilePath))
            {
                // Prefer opening the specific log file if it exists
                target = entry.PrimaryLogFilePath;
            }
            else if (!string.IsNullOrWhiteSpace(entry.LogsFolder) &&
                     Directory.Exists(entry.LogsFolder))
            {
                // Fallback: open the logs folder
                target = entry.LogsFolder;
            }

            if (string.IsNullOrWhiteSpace(target))
            {
                MessageBox.Show(
                    "No logs found on disk for this PID/RUN.",
                    "Logs not found",
                    MessageBoxButton.OK,
                    MessageBoxImage.Warning);
                return;
            }

            try
            {
                if (File.Exists(target))
                {
                    // Open specific log file with default handler
                    Process.Start(new ProcessStartInfo
                    {
                        FileName = target,
                        UseShellExecute = true
                    });
                }
                else
                {
                    // Open folder in Explorer
                    Process.Start(new ProcessStartInfo
                    {
                        FileName = "explorer.exe",
                        Arguments = "\"" + target + "\"",
                        UseShellExecute = true
                    });
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    "Failed to open logs:\n" + target + "\n\n" + ex.Message,
                    "Open error",
                    MessageBoxButton.OK,
                    MessageBoxImage.Error);
            }
        }

        // ---------------- HELPER MODEL ----------------

        private class PidRunLogsEntry
        {
            public string RunName { get; set; }
            public string LogsFolder { get; set; }
            public string PrimaryLogFilePath { get; set; }

            public string LogFileDisplay
            {
                get
                {
                    if (!string.IsNullOrWhiteSpace(PrimaryLogFilePath))
                        return System.IO.Path.GetFileName(PrimaryLogFilePath);
                    if (!string.IsNullOrWhiteSpace(LogsFolder))
                        return "(folder only)";
                    return "(no logs)";
                }
            }
        }
    }
}
