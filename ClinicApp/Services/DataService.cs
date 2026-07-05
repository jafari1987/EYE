using System.IO;
using System.Text.Json;
using ClinicApp.Models;
using OfficeOpenXml;
using OfficeOpenXml.Style;
using System.Drawing;

namespace ClinicApp.Services;

public class DataService
{
    private readonly string _dataFolder;
    private readonly string _patientsFile;
    private readonly string _doctorsFile;
    private readonly string _excelFile;

    public DataService()
    {
        _dataFolder = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
            "EyeClinic");
        Directory.CreateDirectory(_dataFolder);

        _patientsFile = Path.Combine(_dataFolder, "patients.json");
        _doctorsFile  = Path.Combine(_dataFolder, "doctors.json");
        _excelFile    = Path.Combine(_dataFolder, "ClinicData.xlsx");

        ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
    }

    public string ExcelFilePath => _excelFile;
    public string DataFolder => _dataFolder;

    // ── Patients ────────────────────────────────────────────────────────────

    public List<Patient> LoadPatients()
    {
        if (!File.Exists(_patientsFile)) return [];
        var json = File.ReadAllText(_patientsFile);
        return JsonSerializer.Deserialize<List<Patient>>(json) ?? [];
    }

    public void SavePatients(List<Patient> patients)
    {
        var json = JsonSerializer.Serialize(patients, new JsonSerializerOptions { WriteIndented = true });
        File.WriteAllText(_patientsFile, json);
        ExportToExcelFull(patients, LoadDoctors());
    }

    // ── Doctors ─────────────────────────────────────────────────────────────

    public List<Doctor> LoadDoctors()
    {
        if (!File.Exists(_doctorsFile)) return GetDefaultDoctors();
        var json = File.ReadAllText(_doctorsFile);
        var list = JsonSerializer.Deserialize<List<Doctor>>(json);
        return (list == null || list.Count == 0) ? GetDefaultDoctors() : list;
    }

    public void SaveDoctors(List<Doctor> doctors)
    {
        var json = JsonSerializer.Serialize(doctors, new JsonSerializerOptions { WriteIndented = true });
        File.WriteAllText(_doctorsFile, json);
        // Sync doctors sheet in Excel too
        ExportToExcelFull(LoadPatients(), doctors);
    }

    private static List<Doctor> GetDefaultDoctors() =>
    [
        new Doctor { Id = 1, Name = "دکتر نمونه" }
    ];

    // ── Excel Export ─────────────────────────────────────────────────────────

    public void ExportToExcel(List<Patient> patients)
    {
        using var package = new ExcelPackage();

        // Sheet 1: All data
        var wsAll = package.Workbook.Worksheets.Add("همه بیماران");
        WritePatientSheet(wsAll, patients);

        // Sheet 2+: Per month
        var groups = patients
            .GroupBy(p => new { p.Date.Year, p.Date.Month })
            .OrderByDescending(g => g.Key.Year).ThenByDescending(g => g.Key.Month);

        foreach (var g in groups)
        {
            var name = $"{PersianMonthName(g.Key.Month)} {g.Key.Year}";
            // Excel sheet names max 31 chars
            if (name.Length > 31) name = name[..31];
            var ws = package.Workbook.Worksheets.Add(name);
            WritePatientSheet(ws, [.. g]);
        }

        package.SaveAs(new FileInfo(_excelFile));
    }

    private static void WritePatientSheet(ExcelWorksheet ws, List<Patient> patients)
    {
        // Right-to-left
        ws.View.RightToLeft = true;

        // Header
        string[] headers = ["#", "نام بیمار", "عنوان تصویربرداری", "قیمت (تومان)", "پزشک ارجاع‌دهنده", "تاریخ", "یادداشت"];
        for (int c = 0; c < headers.Length; c++)
        {
            ws.Cells[1, c + 1].Value = headers[c];
            ws.Cells[1, c + 1].Style.Font.Bold = true;
            ws.Cells[1, c + 1].Style.Fill.PatternType = ExcelFillStyle.Solid;
            ws.Cells[1, c + 1].Style.Fill.BackgroundColor.SetColor(Color.FromArgb(0x1A, 0x73, 0xE8));
            ws.Cells[1, c + 1].Style.Font.Color.SetColor(Color.White);
            ws.Cells[1, c + 1].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
        }

        // Rows
        for (int r = 0; r < patients.Count; r++)
        {
            var p = patients[r];
            ws.Cells[r + 2, 1].Value = r + 1;
            ws.Cells[r + 2, 2].Value = p.PatientName;
            ws.Cells[r + 2, 3].Value = p.ImageTitle;
            ws.Cells[r + 2, 4].Value = p.Price;
            ws.Cells[r + 2, 4].Style.Numberformat.Format = "#,##0";
            ws.Cells[r + 2, 5].Value = p.DoctorName;
            ws.Cells[r + 2, 6].Value = p.Date.ToString("yyyy/MM/dd");
            ws.Cells[r + 2, 7].Value = p.Notes;

            if (r % 2 == 1)
            {
                for (int c = 1; c <= 7; c++)
                {
                    ws.Cells[r + 2, c].Style.Fill.PatternType = ExcelFillStyle.Solid;
                    ws.Cells[r + 2, c].Style.Fill.BackgroundColor.SetColor(Color.FromArgb(0xF0, 0xF4, 0xFF));
                }
            }
        }

        // Summary row
        int last = patients.Count + 2;
        ws.Cells[last, 1].Value = "جمع کل";
        ws.Cells[last, 1].Style.Font.Bold = true;
        ws.Cells[last, 4].Formula = $"SUM(D2:D{patients.Count + 1})";
        ws.Cells[last, 4].Style.Font.Bold = true;
        ws.Cells[last, 4].Style.Numberformat.Format = "#,##0";
        ws.Cells[last, 4].Style.Fill.PatternType = ExcelFillStyle.Solid;
        ws.Cells[last, 4].Style.Fill.BackgroundColor.SetColor(Color.FromArgb(0xE8, 0xF5, 0xE9));

        ws.Cells[ws.Dimension?.Address ?? "A1"].AutoFitColumns(8, 60);
    }

    // ── Monthly Report ───────────────────────────────────────────────────────

    public MonthlyReport GetMonthlyReport(List<Patient> patients, int year, int month)
    {
        var filtered = patients.Where(p => p.Date.Year == year && p.Date.Month == month).ToList();

        return new MonthlyReport
        {
            Year  = year,
            Month = month,
            Patients = filtered,
            TotalRevenue = filtered.Sum(p => p.Price),
            TotalCount   = filtered.Count,
            ByDoctor = filtered
                .GroupBy(p => p.DoctorName)
                .Select(g => new DoctorSummary
                {
                    DoctorName = g.Key,
                    Count      = g.Count(),
                    Revenue    = g.Sum(p => p.Price)
                })
                .OrderByDescending(d => d.Revenue)
                .ToList()
        };
    }

    private static string PersianMonthName(int month) => month switch
    {
        1  => "January",  2  => "February", 3  => "March",
        4  => "April",    5  => "May",       6  => "June",
        7  => "July",     8  => "August",    9  => "September",
        10 => "October",  11 => "November",  12 => "December",
        _  => month.ToString()
    };
}

public class MonthlyReport
{
    public int Year { get; set; }
    public int Month { get; set; }
    public List<Patient> Patients { get; set; } = [];
    public decimal TotalRevenue { get; set; }
    public int TotalCount { get; set; }
    public List<DoctorSummary> ByDoctor { get; set; } = [];
}

public class DoctorSummary
{
    public string DoctorName { get; set; } = string.Empty;
    public int Count { get; set; }
    public decimal Revenue { get; set; }
}
