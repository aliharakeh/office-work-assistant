using System.ComponentModel;
using System.Windows;
using System.Windows.Controls;
using OfficeWorkAssistant.Features.Pipeline;
using OfficeWorkAssistant.Features.Scan;

namespace OfficeWorkAssistant.Views
{
    // The window holds the modes: Builder (the pipeline canvas and its step settings),
    // Run (a saved pipeline with only the file and folder choices the person running it needs)
    // and Scan (scan pages from a scanner into one PDF).
    public partial class MainWindow : Window
    {
        readonly PipelinePage _pipeline = new PipelinePage();
        readonly RunnerPage _runner = new RunnerPage();
        ScanPage _scan;

        public MainWindow()
        {
            InitializeComponent();
            Closing += MainWindow_Closing;
            ShowMode();
        }

        void Mode_Checked(object sender, RoutedEventArgs e)
        {
            ShowMode();
        }

        void ShowMode()
        {
            // The radios are set while the XAML is still loading.
            if (Root == null || ModeHint == null)
                return;
            Page page;
            if (BuilderMode.IsChecked == true)
            {
                ModeHint.Text = "Build and edit pipelines: add steps, connect them, and fill in their settings.";
                page = _pipeline;
            }
            else if (ScanMode.IsChecked == true)
            {
                ModeHint.Text = "Scan pages from a connected scanner, then save them all as one PDF.";
                // Made on first use, so starting the app never waits for the scanner.
                if (_scan == null)
                    _scan = new ScanPage();
                page = _scan;
            }
            else
            {
                ModeHint.Text = "Run a saved pipeline: choose the files and folders it needs, then press Run.";
                page = _runner;
            }
            if (!ReferenceEquals(Root.Content, page))
                Root.Navigate(page);
        }

        void MainWindow_Closing(object sender, CancelEventArgs e)
        {
            if (!_pipeline.CanClose() || (_scan != null && !_scan.CanClose()))
                e.Cancel = true;
        }
    }
}
