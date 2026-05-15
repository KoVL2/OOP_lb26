using System;
using System.IO;
using System.Linq;
using System.Windows.Forms;
using Word = Microsoft.Office.Interop.Word;

namespace WordTemplateGenerator
{
    public partial class Form1 : Form
    {
        public Form1()
        {
            InitializeComponent();
        }

        private void btnGenerate_Click(object sender, EventArgs e)
        {
            string templatePath = Path.Combine(Application.StartupPath, "Templates", "Protokol_Template.dotx");

            if (!File.Exists(templatePath))
            {
                MessageBox.Show($"Шаблон не знайдено!\n{templatePath}", "Помилка",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            saveFileDialog1.Filter = "Word Document|*.docx";
            saveFileDialog1.FileName = $"Протокол_{DateTime.Now:yyyyMMdd_HHmmss}";

            if (saveFileDialog1.ShowDialog() != DialogResult.OK)
                return;

            Word.Application wordApp = null;
            Word.Document wordDoc = null;

            try
            {
                wordApp = new Word.Application();
                wordApp.Visible = false;
                wordDoc = wordApp.Documents.Open(templatePath);

                //1 блок
                SetContentControlValue(wordDoc, "CompanyName", txtCompanyName.Text);
                SetContentControlValue(wordDoc, "Location", txtLocation.Text);

                if (dtpDate != null)
                    SetContentControlValue(wordDoc, "Date", dtpDate.Value.ToShortDateString());
                else
                    SetContentControlValue(wordDoc, "Date", DateTime.Now.ToShortDateString());

                SetContentControlValue(wordDoc, "Attendees", txtAttendees.Text);
                SetContentControlValue(wordDoc, "Time", txtTime.Text);

                //2 блок
                SetContentControlValue(wordDoc, "Agenda1", txtAgenda1.Text);
                SetContentControlValue(wordDoc, "Agenda2", txtAgenda2.Text);
                SetContentControlValue(wordDoc, "Agenda3", txtAgenda3.Text);
                SetContentControlValue(wordDoc, "Agenda4", txtAgenda4.Text);
                SetContentControlValue(wordDoc, "Agenda5", txtAgenda5.Text);
                SetContentControlValue(wordDoc, "Agenda6", txtAgenda6.Text);

                //3 блок
                for (int i = 1; i <= 5; i++)
                {
                    //Рішення
                    TextBox txtDecision = Controls.Find($"txtDecision{i}", true).FirstOrDefault() as TextBox;
                    if (txtDecision != null)
                        SetContentControlValue(wordDoc, $"Decision{i}", txtDecision.Text);

                    //Відповідальний
                    TextBox txtResponsible = Controls.Find($"txtResponsible{i}", true).FirstOrDefault() as TextBox;
                    if (txtResponsible != null)
                        SetContentControlValue(wordDoc, $"Responsible{i}", txtResponsible.Text);

                    //Крайній термін
                    DateTimePicker dtpDeadline = Controls.Find($"dtpDeadline{i}", true).FirstOrDefault() as DateTimePicker;
                    if (dtpDeadline != null)
                        SetContentControlValue(wordDoc, $"Deadline{i}", dtpDeadline.Value.ToShortDateString());

                    //Статус
                    ComboBox cmbStatus = Controls.Find($"cmbStatus{i}", true).FirstOrDefault() as ComboBox;
                    if (cmbStatus != null)
                        SetContentControlValue(wordDoc, $"Status{i}", cmbStatus.Text);
                }

                // Збереження документа
                wordDoc.SaveAs2(saveFileDialog1.FileName);
                wordDoc.Close();
                wordApp.Quit();

                MessageBox.Show("Протокол успішно створено!", "Успіх",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);

                if (MessageBox.Show("Відкрити документ?", "Відкриття",
                    MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes)
                {
                    System.Diagnostics.Process.Start(saveFileDialog1.FileName);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Помилка: {ex.Message}", "Помилка",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                //правильне завершення роботи з Word
                if (wordDoc != null)
                {
                    try { wordDoc.Close(false); } catch { }
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(wordDoc);
                    wordDoc = null;
                }

                if (wordApp != null)
                {
                    try { wordApp.Quit(); } catch { }
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(wordApp);
                    wordApp = null;
                }

                GC.Collect();
                GC.WaitForPendingFinalizers();
            }
        }

        private void SetContentControlValue(Word.Document doc, string title, string value)
        {
            if (string.IsNullOrEmpty(value)) return;

            foreach (Word.ContentControl control in doc.ContentControls)
            {
                if (control.Title == title)
                {
                    control.Range.Text = value;
                    break;
                }
            }
        }
    }
}