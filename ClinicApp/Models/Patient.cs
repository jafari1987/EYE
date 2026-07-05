namespace ClinicApp.Models;

public class Patient
{
    public int Id { get; set; }
    public string PatientName { get; set; } = string.Empty;
    public string ImageTitle { get; set; } = string.Empty;
    public decimal Price { get; set; }
    public string DoctorName { get; set; } = string.Empty;
    public DateTime Date { get; set; } = DateTime.Today;
    public string? Notes { get; set; }
}
