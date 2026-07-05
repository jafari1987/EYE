using System.Windows;
using System.Windows.Controls;
using ClinicApp.Models;

namespace ClinicApp.Views;

public partial class DoctorsWindow : Window
{
    public List<Doctor> Doctors { get; private set; }
    private bool _editMode;

    public DoctorsWindow(List<Doctor> doctors)
    {
        InitializeComponent();
        Doctors = doctors.Select(d => new Doctor { Id = d.Id, Name = d.Name }).ToList();
        Loaded += (_, _) => LbDoctors.ItemsSource = Doctors;
    }

    private void LbDoctors_SelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        if (LbDoctors.SelectedItem is Doctor d)
        {
            TxtDoctorName.Text  = d.Name;
            BtnAddEdit.Content  = "✏ ویرایش  |  Edit";
            BtnDelete.IsEnabled = true;
            _editMode = true;
        }
        else
        {
            BtnAddEdit.Content  = "➕ افزودن";
            BtnDelete.IsEnabled = false;
            _editMode = false;
        }
    }

    private void TxtDoctorName_Changed(object sender, TextChangedEventArgs e)
    {
        BtnAddEdit.IsEnabled = !string.IsNullOrWhiteSpace(TxtDoctorName.Text);
    }

    private void AddEdit_Click(object sender, RoutedEventArgs e)
    {
        var name = TxtDoctorName.Text.Trim();
        if (string.IsNullOrEmpty(name)) return;

        if (_editMode && LbDoctors.SelectedItem is Doctor sel)
        {
            sel.Name = name;
        }
        else
        {
            if (Doctors.Any(d => d.Name.Equals(name, StringComparison.OrdinalIgnoreCase)))
            {
                MessageBox.Show("این پزشک قبلاً اضافه شده  |  Doctor already exists.",
                    "تکراری  |  Duplicate", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }
            var id = Doctors.Count > 0 ? Doctors.Max(d => d.Id) + 1 : 1;
            Doctors.Add(new Doctor { Id = id, Name = name });
        }

        LbDoctors.Items.Refresh();
        TxtDoctorName.Text = "";
        LbDoctors.SelectedItem = null;
    }

    private void Delete_Click(object sender, RoutedEventArgs e)
    {
        if (LbDoctors.SelectedItem is not Doctor d) return;
        if (MessageBox.Show($"حذف دکتر «{d.Name}»؟\nDelete \"{d.Name}\"?",
                "تأیید  |  Confirm", MessageBoxButton.YesNo, MessageBoxImage.Warning)
            != MessageBoxResult.Yes) return;

        Doctors.Remove(d);
        LbDoctors.Items.Refresh();
        TxtDoctorName.Text = "";
    }

    private void Ok_Click(object sender, RoutedEventArgs e)
    {
        DialogResult = true;
        Close();
    }

    private void Cancel_Click(object sender, RoutedEventArgs e) => Close();
}
