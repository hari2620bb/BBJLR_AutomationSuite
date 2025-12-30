using System;
using System.Collections.Generic;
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
using BBJLR.AutomationSuite.UI.Views;
using MahApps.Metro.Controls;

namespace BBJLR.AutomationSuite.UI
{
    /// <summary>
    /// Interaction logic for MainWindow.xaml
    /// </summary>
    public partial class MainWindow : MetroWindow
    {
        public MainWindow()
        {
            InitializeComponent();

            ShowHomeView();
        }

        // ---------- View switching helpers ----------

        // ---------- NAVIGATION STATE ----------

        private void ShowHomeView()
        {
            HomeView.Visibility = Visibility.Visible;
            ToolsHubView.Visibility = Visibility.Collapsed;
            AutomationSuiteView.Visibility = Visibility.Collapsed;

            MainContent.Content = null; // no tool selected on home

            // restart video
            if (HeroVideo.Source != null)
            {
                HeroVideo.Position = TimeSpan.Zero;
                HeroVideo.Play();
            }
        }

        private void ShowToolsHubView()
        {
            HomeView.Visibility = Visibility.Collapsed;
            ToolsHubView.Visibility = Visibility.Visible;
            AutomationSuiteView.Visibility = Visibility.Collapsed;

            // pause video if it was playing
            try { HeroVideo.Pause(); } catch { }
        }

        private void ShowAutomationSuiteView()
        {
            HomeView.Visibility = Visibility.Collapsed;
            ToolsHubView.Visibility = Visibility.Collapsed;
            AutomationSuiteView.Visibility = Visibility.Visible;

            try { HeroVideo.Pause(); } catch { }

            // default tool: Test Case Runner
            if (MainContent.Content == null || !(MainContent.Content is TestRunnerView))
            {
                MainContent.Content = new TestRunnerView();
            }
        }

        // ---------- TOP NAV BUTTONS ----------

        private void HomeButton_Click(object sender, RoutedEventArgs e)
        {
            ShowHomeView();
        }

        private void ToolsButton_Click(object sender, RoutedEventArgs e)
        {
            ShowToolsHubView();
        }

        private void ReportsButton_Click(object sender, RoutedEventArgs e)
        {
            // For now just navigate to Tools hub or show TODO
            ShowToolsHubView();
            MessageBox.Show("Reports dashboard will be added later.", "Coming soon");
        }

        private void AboutButton_Click(object sender, RoutedEventArgs e)
        {
            MessageBox.Show("BB × Jaguar Vehicle Test Automation Suite", "About");
        }

        // ---------- TOOLS HUB ACTIONS ----------

        private void OpenAutomationSuite_Click(object sender, RoutedEventArgs e)
        {
            ShowAutomationSuiteView();
        }

        // ---------- SIDEBAR ACTIONS ----------

        private void TestRunnerButton_Click(object sender, RoutedEventArgs e)
        {
            ShowAutomationSuiteView();
            MainContent.Content = new TestRunnerView();
        }

        // ---------- VIDEO HANDLERS ----------

        private void HeroVideo_Loaded(object sender, RoutedEventArgs e)
        {
            // Video is deployed as: /bin/.../Resources/Media/jlr_hero_loop.mp4
            string videoPath = System.IO.Path.Combine(
                AppDomain.CurrentDomain.BaseDirectory,
                "Resources",
                "Media",
                "jlr_hero_loop.mp4");

            if (System.IO.File.Exists(videoPath))
            {
                HeroVideo.Source = new Uri(videoPath, UriKind.Absolute);
                HeroVideo.Position = TimeSpan.Zero;
                HeroVideo.Play();
            }
            else
            {
                Console.WriteLine("Hero video not found: " + videoPath);
            }
        }

        private void HeroVideo_MediaEnded(object sender, RoutedEventArgs e)
        {
            HeroVideo.Position = TimeSpan.Zero;
            HeroVideo.Play();
        }

        // ... existing ShowHomeView / ShowToolsHubView / ShowAutomationSuiteView /
        //     top-nav handlers / TestRunnerButton_Click / video handlers stay AS-IS

        private void LogAnalyzerButton_Click(object sender, RoutedEventArgs e)
        {
            ShowAutomationSuiteView();
            MainContent.Content = new LogAnalyzerView();
        }

        private void ReportExplorerButton_Click(object sender, RoutedEventArgs e)
        {
            ShowAutomationSuiteView();
            MainContent.Content = new ReportExplorerView();
        }
    }

}
