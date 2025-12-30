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
    /// Interaction logic for ReportExplorerView.xaml
    /// </summary>
    public partial class ReportExplorerView : UserControl
    {
        // Same config filename as TestRunnerView
        private const string ConfigFileName = "automation_runner.config";

        public ReportExplorerView()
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
                Debug.WriteLine("ReportExplorer: failed to load config: " + ex);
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

        // ---------------- TREE BUILDING ----------------

        private void RefreshTree()
        {
            ReportTree.Items.Clear();

            string root = RunRootTextBox.Text?.Trim() ?? string.Empty;
            if (string.IsNullOrWhiteSpace(root) || !Directory.Exists(root))
            {
                InfoTextBlock.Text = "Run root not set or does not exist. Please browse to the folder used as Run Output Root.";
                return;
            }

            try
            {
                // Dictionary: PID -> TreeViewItem (PID node)
                var pidNodes = new Dictionary<string, TreeViewItem>(StringComparer.OrdinalIgnoreCase);

                // RUN folders: RUN_01_ddMMyyyy, RUN_02_ddMMyyyy, ...
                var runDirs = Directory.GetDirectories(root, "RUN_*", SearchOption.TopDirectoryOnly)
                                       .OrderBy(d => d)
                                       .ToList();

                foreach (var runDir in runDirs)
                {
                    string runName = System.IO.Path.GetFileName(runDir); // e.g. RUN_01_04122025

                    // PID folders inside each RUN
                    var pidDirs = Directory.GetDirectories(runDir, "*", SearchOption.TopDirectoryOnly)
                                           .OrderBy(d => d);

                    foreach (var pidDir in pidDirs)
                    {
                        string pidName = System.IO.Path.GetFileName(pidDir);

                        if (!pidNodes.TryGetValue(pidName, out var pidNode))
                        {
                            pidNode = new TreeViewItem
                            {
                                Header = pidName,
                                IsExpanded = true
                            };
                            pidNodes[pidName] = pidNode;
                            ReportTree.Items.Add(pidNode);
                        }

                        // This run under the PID
                        var runNode = new TreeViewItem
                        {
                            Header = runName,
                            IsExpanded = false
                        };

                        // Latest report file under this PID folder
                        string reportPath = FindLatestReportForPid(pidDir);
                        if (!string.IsNullOrEmpty(reportPath))
                        {
                            var reportItem = new TreeViewItem
                            {
                                Header = "Report",
                                Tag = reportPath
                            };
                            runNode.Items.Add(reportItem);
                        }

                        // Logs folder = <pidDir>\logs
                        string logsFolder = System.IO.Path.Combine(pidDir, "logs");
                        if (Directory.Exists(logsFolder))
                        {
                            var logsItem = new TreeViewItem
                            {
                                Header = "Logs",
                                Tag = logsFolder
                            };
                            runNode.Items.Add(logsItem);
                        }

                        // Only add run node if it has at least one child
                        if (runNode.Items.Count > 0)
                        {
                            pidNode.Items.Add(runNode);
                        }
                    }
                }

                if (pidNodes.Count == 0)
                {
                    InfoTextBlock.Text = "No RUN_* folders or PID subfolders found under the selected Run Output Root.";
                }
                else
                {
                    InfoTextBlock.Text = "Grouped as PID → RUN_xx_ddMMyyyy → (Report / Logs). Double-click a node to open the file/folder.";
                }
            }
            catch (Exception ex)
            {
                InfoTextBlock.Text = "Error while scanning runs: " + ex.Message;
                Debug.WriteLine("ReportExplorer: RefreshTree failed: " + ex);
            }
        }

        private string FindLatestReportForPid(string pidDir)
        {
            try
            {
                // Python side creates: Report_<timestamp>.pdf in the PID folder
                var pdfs = Directory.GetFiles(pidDir, "Report_*.pdf", SearchOption.TopDirectoryOnly);
                if (pdfs.Length == 0)
                    return string.Empty;

                var latest = pdfs.OrderByDescending(File.GetLastWriteTime).First();
                return latest;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("ReportExplorer: FindLatestReportForPid failed: " + ex);
                return string.Empty;
            }
        }

        // ---------------- DOUBLE-CLICK OPEN ----------------

        private void ReportTree_MouseDoubleClick(object sender, MouseButtonEventArgs e)
        {
            var item = GetTreeViewItemClicked(e.OriginalSource as DependencyObject);
            if (item == null)
                return;

            if (item.Tag is string path && !string.IsNullOrWhiteSpace(path))
            {
                try
                {
                    if (Directory.Exists(path))
                    {
                        // Open folder in Explorer
                        Process.Start(new ProcessStartInfo
                        {
                            FileName = "explorer.exe",
                            Arguments = "\"" + path + "\"",
                            UseShellExecute = true
                        });
                    }
                    else if (File.Exists(path))
                    {
                        // Open file with default handler (PDF viewer, etc.)
                        Process.Start(new ProcessStartInfo
                        {
                            FileName = path,
                            UseShellExecute = true
                        });
                    }
                    else
                    {
                        MessageBox.Show(
                            $"Target does not exist on disk:\n{path}",
                            "Not found",
                            MessageBoxButton.OK,
                            MessageBoxImage.Warning);
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show(
                        $"Failed to open:\n{path}\n\n{ex.Message}",
                        "Open error",
                        MessageBoxButton.OK,
                        MessageBoxImage.Error);
                }
            }
        }

        private TreeViewItem GetTreeViewItemClicked(DependencyObject source)
        {
            while (source != null && !(source is TreeViewItem))
            {
                source = System.Windows.Media.VisualTreeHelper.GetParent(source);
            }
            return source as TreeViewItem;
        }
    }
}
