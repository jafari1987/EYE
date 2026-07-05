using System.Diagnostics;
using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using ClinicApp.Models;
using ClinicApp.Services;

namespace ClinicApp.Views;

public partial class MainWindow : Window
{
    private readonly DataService _data = new();
    private List<Patient> _all = [];
    private List<Doctor>  _doctors = [];
    private bool _suppressEvents;

    public MainWindow()
    {
        InitializeComponent();
        Loaded += MainWindow_Loaded;
    }

    private void MainWindow_Loaded(object sender, RoutedEventArgs e)
    {
        DateDisplay.Text = DateTime.Now.ToString("dddd, MMM dd yyyy");
        TxtExcelPath.Text = "📁 " + _data.ExcelFilePath;
        _all     = _data.LoadPatients();
        _doctors = _data.LoadDoctors();
        RefreshDoctorCombos();
        RefreshMonthCombos();
        RefreshReportCombos();
        RefreshTodayGrid();
        RefreshAllGrid();
        SetStatus("داده‌ها بارگذاری شدند  |  Data loaded");
    }

    // ── Refresh helpers ──────────────────────────────────────────────────────

    private void RefreshDoctorCombos()
    {
        var names = _doctors.Select(d => d.Name).ToList();
        CmbDoctor.ItemsSource = null;
        CmbDoctor.ItemsSource = names;

        var allOpt = new List<string> { "— همه —  All —" };
        allOpt.AddRange(names);
        CmbFilterDoctor.ItemsSource = null;
        CmbFilterDoctor.ItemsSource = allOpt;
        _suppressEvents = true;
        CmbFilterDoctor.SelectedIndex = 0;
        _suppressEvents = false;
    }

    private void RefreshMonthCombos()
    {
        var months = Enumerable.Range(1, 12)
            .Select(m => new { Value = m, Label = $"{m:00} — {MonthName(m)}" })
            .ToList();

        var allOpt = new List<object> { new { Value = 0, Label = "— همه —  All —" } };
        allOpt.AddRange(months.Cast<object>());

        CmbFilterMonth.DisplayMemberPath = "Label";
        CmbFilterMonth.SelectedValuePath = "Value";
        CmbFilterMonth.ItemsSource = allOpt;
        _suppressEvents = true;
        CmbFilterMonth.SelectedIndex = 0;
        _suppressEvents = false;
    }

    private void RefreshReportCombos()
    {
        var years = _all.Select(p => p.Date.Year).Distinct().OrderByDescending(y => y).ToList();
        if (!years.Contains(DateTime.Now.Year)) years.Insert(0, DateTime.Now.Year);
        CmbReportYear.ItemsSource = years;
        CmbReportYear.SelectedItem = DateTime.Now.Year;

        var months = Enumerable.Range(1, 12)
            .Select(m => new { Value = m, Label = $"{m:00} — {MonthName(m)}" })
            .ToList();
        CmbReportMonth.DisplayMemberPath = "Label";
        CmbReportMonth.SelectedValuePath = "Value";
        CmbReportMonth.ItemsSource = months;
        CmbReportMonth.SelectedValue = DateTime.Now.Month;
    }

    private void RefreshTodayGrid()
    {
        var today = _all.Where(p => p.Date.Date == DateTime.Today)
                        .OrderByDescending(p => p.Id).ToList();
        DgToday.ItemsSource = today;
        TxtTodayCount.Text = today.Count.ToString();
        TxtTodayTotal.Text = today.Sum(p => p.Price).ToString("N0") + " تومان";
    }

    private void RefreshAllGrid()
    {
        var filtered = _all.AsEnumerable();

        if (!string.IsNullOrWhiteSpace(TxtSearch.Text))
        {
            var q = TxtSearch.Text.Trim().ToLower();
            filtered = filtered.Where(p =>
                p.PatientName.ToLower().Contains(q) ||
                p.ImageTitle.ToLower().Contains(q)  ||
                p.DoctorName.ToLower().Contains(q));
        }

        if (CmbFilterDoctor.SelectedIndex > 0)
        {
            var doc = CmbFilterDoctor.SelectedItem as string ?? "";
            filtered = filtered.Where(p => p.DoctorName == doc);
        }

        if (CmbFilterMonth.SelectedValue is int mv && mv > 0)
            filtered = filtered.Where(p => p.Date.Month == mv);

        var list = filtered.OrderByDescending(p => p.Date).ThenByDescending(p => p.Id).ToList();
        DgAll.ItemsSource = list;
        TxtAllCount.Text = list.Count.ToString();
        TxtAllTotal.Text = list.Sum(p => p.Price).ToString("N0") + " تومان";
    }

    // ── Form events ──────────────────────────────────────────────────────────

    private void Form_Changed(object sender, EventArgs e)
    {
        BtnSave.IsEnabled =
            !string.IsNullOrWhiteSpace(TxtPatientName.Text) &&
            !string.IsNullOrWhiteSpace(TxtImageTitle.Text)  &&
            decimal.TryParse(TxtPrice.Text, out _)          &&
            CmbDoctor.SelectedItem != null;
    }

    private void NumericOnly_PreviewTextInput(object sender, TextCompositionEventArgs e)
    {
        e.Handled = !Regex.IsMatch(e.Text, @"[\d.]");
    }

    private void SavePatient_Click(object sender, RoutedEventArgs e)
    {
        if (!decimal.TryParse(TxtPrice.Text, out decimal price)) return;

        var patient = new Patient
        {
            Id          = _all.Count > 0 ? _all.Max(p => p.Id) + 1 : 1,
            PatientName = TxtPatientName.Text.Trim(),
            ImageTitle  = TxtImageTitle.Text.Trim(),
            Price       = price,
            DoctorName  = CmbDoctor.SelectedItem?.ToString() ?? "",
            Date        = DpDate.SelectedDate ?? DateTime.Today,
            Notes       = TxtNotes.Text.Trim()
        };

        _all.Add(patient);
        _data.SavePatients(_all);
        RefreshTodayGrid();
        RefreshAllGrid();
        ClearForm_Click(sender, e);
        SetStatus($"بیمار ذخیره شد: {patient.PatientName}  |  Patient saved");
    }

    private void ClearForm_Click(object sender, RoutedEventArgs e)
    {
        TxtPatientName.Text  = "";
        TxtImageTitle.Text   = "";
        TxtPrice.Text        = "";
        TxtNotes.Text        = "";
        CmbDoctor.SelectedIndex = -1;
        DpDate.SelectedDate  = DateTime.Today;
        TxtPatientName.Focus();
    }

    private void DeletePatient_Click(object sender, RoutedEventArgs e)
    {
        if (DgToday.SelectedItem is not Patient p) return;
        if (MessageBox.Show(
                $"حذف بیمار «{p.PatientName}»؟\nDelete patient \"{p.PatientName}\"?",
                "تأیید حذف  |  Confirm Delete",
                MessageBoxButton.YesNo, MessageBoxImage.Warning) != MessageBoxResult.Yes) return;

        _all.Remove(p);
        _data.SavePatients(_all);
        RefreshTodayGrid();
        RefreshAllGrid();
        SetStatus("بیمار حذف شد  |  Patient deleted");
    }

    private void DgToday_SelectionChanged(object sender, SelectionChangedEventArgs e) { }

    // ── Filter events ────────────────────────────────────────────────────────

    private void Search_Changed(object sender, TextChangedEventArgs e)   => RefreshAllGrid();

    private void Filter_Changed(object sender, SelectionChangedEventArgs e)
    {
        if (_suppressEvents) return;
        RefreshAllGrid();
    }

    private void ClearFilter_Click(object sender, RoutedEventArgs e)
    {
        TxtSearch.Text = "";
        _suppressEvents = true;
        CmbFilterDoctor.SelectedIndex = 0;
        CmbFilterMonth.SelectedIndex  = 0;
        _suppressEvents = false;
        RefreshAllGrid();
    }

    private void OpenExcel_Click(object sender, RoutedEventArgs e)
    {
        try { Process.Start(new ProcessStartInfo(_data.ExcelFilePath) { UseShellExecute = true }); }
        catch (Exception ex) { MessageBox.Show(ex.Message, "خطا  |  Error"); }
    }

    private void ExcelPath_Click(object sender, MouseButtonEventArgs e) =>
        OpenExcel_Click(sender, new RoutedEventArgs());

    // ── Report ───────────────────────────────────────────────────────────────

    private void Report_Changed(object sender, SelectionChangedEventArgs e) { }

    private void GenerateReport_Click(object sender, RoutedEventArgs e)
    {
        if (CmbReportYear.SelectedItem is not int year) return;
        if (CmbReportMonth.SelectedValue is not int month) return;

        var rpt = _data.GetMonthlyReport(_all, year, month);
        DgReport.ItemsSource         = rpt.Patients;
        TxtRptCount.Text             = rpt.TotalCount.ToString();
        TxtRptRevenue.Text           = rpt.TotalRevenue.ToString("N0");
        IcDoctorSummary.ItemsSource  = rpt.ByDoctor;
        SetStatus($"گزارش {MonthName(month)} {year} تولید شد  |  Report generated");
    }

    private void ExportMonthly_Click(object sender, RoutedEventArgs e)
    {
        _data.ExportToExcel(_all);
        SetStatus("فایل اکسل به‌روز شد  |  Excel file updated");
        OpenExcel_Click(sender, new RoutedEventArgs());
    }

    // ── Manage Doctors ───────────────────────────────────────────────────────

    private void ManageDoctors_Click(object sender, RoutedEventArgs e)
    {
        var dlg = new DoctorsWindow(_doctors) { Owner = this };
        if (dlg.ShowDialog() == true)
        {
            _doctors = dlg.Doctors;
            _data.SaveDoctors(_doctors);
            RefreshDoctorCombos();
            SetStatus("لیست پزشکان به‌روز شد  |  Doctors updated");
        }
    }

    // ── Utilities ────────────────────────────────────────────────────────────

    private void SetStatus(string msg)
    {
        TxtStatus.Text = msg;
    }

    private static string MonthName(int m) => m switch
    {
        1 => "January", 2 => "February", 3 => "March",    4 => "April",
        5 => "May",     6 => "June",     7 => "July",     8 => "August",
        9 => "September", 10 => "October", 11 => "November", 12 => "December",
        _ => m.ToString()
    };
}
