using System;
using System.Windows.Forms;

namespace WordTemplateGenerator
{
    public partial class Form1 : Form
    {
        private SaveFileDialog saveFileDialog1;

        public Form1()
        {
            InitializeComponent();
            this.Text = "Генератор документів із шаблону Word";
            this.Size = new System.Drawing.Size(500, 450);
            CreateControls();
            CreateSaveFileDialog();
        }

        private void CreateSaveFileDialog()
        {
            saveFileDialog1 = new SaveFileDialog();
            saveFileDialog1.Filter = "Word Document|*.docx";
            saveFileDialog1.Title = "Зберегти документ";
        }

        private void CreateControls()
        {
            int y = 20;

            Label lblFIO = new Label() { Text = "ПІБ:", Location = new System.Drawing.Point(20, y), Size = new System.Drawing.Size(80, 25) };
            TextBox txtFIO = new TextBox() { Location = new System.Drawing.Point(120, y), Size = new System.Drawing.Size(200, 25) };

            Label lblPosition = new Label() { Text = "Посада:", Location = new System.Drawing.Point(20, y + 35), Size = new System.Drawing.Size(80, 25) };
            TextBox txtPosition = new TextBox() { Location = new System.Drawing.Point(120, y + 35), Size = new System.Drawing.Size(200, 25) };

            Label lblCompany = new Label() { Text = "Компанія:", Location = new System.Drawing.Point(20, y + 70), Size = new System.Drawing.Size(80, 25) };
            TextBox txtCompany = new TextBox() { Location = new System.Drawing.Point(120, y + 70), Size = new System.Drawing.Size(200, 25) };

            Label lblPhone = new Label() { Text = "Телефон:", Location = new System.Drawing.Point(20, y + 105), Size = new System.Drawing.Size(80, 25) };
            TextBox txtPhone = new TextBox() { Location = new System.Drawing.Point(120, y + 105), Size = new System.Drawing.Size(200, 25) };

            Label lblEmail = new Label() { Text = "Email:", Location = new System.Drawing.Point(20, y + 140), Size = new System.Drawing.Size(80, 25) };
            TextBox txtEmail = new TextBox() { Location = new System.Drawing.Point(120, y + 140), Size = new System.Drawing.Size(200, 25) };

            Button btnGenerate = new Button() { Text = "Створити документ", Location = new System.Drawing.Point(150, y + 190), Size = new System.Drawing.Size(150, 35) };
            btnGenerate.Click += (s, e) => GenerateDocument(txtFIO.Text, txtPosition.Text, txtCompany.Text, txtPhone.Text, txtEmail.Text);

            this.Controls.Add(lblFIO);
            this.Controls.Add(txtFIO);
            this.Controls.Add(lblPosition);
            this.Controls.Add(txtPosition);
            this.Controls.Add(lblCompany);
            this.Controls.Add(txtCompany);
            this.Controls.Add(lblPhone);
            this.Controls.Add(txtPhone);
            this.Controls.Add(lblEmail);
            this.Controls.Add(txtEmail);
            this.Controls.Add(btnGenerate);
        }

        private void GenerateDocument(string fio, string position, string company, string phone, string email)
        {
            try
            {
                if (string.IsNullOrEmpty(fio))
                {
                    MessageBox.Show("Введіть ПІБ", "Помилка");
                    return;
                }

                string templatePath = @"C:\Templates\BusinessCard.dotx";

                if (!System.IO.File.Exists(templatePath))
                {
                    MessageBox.Show($"Шаблон не знайдено: {templatePath}\n\nСтворіть папку C:\\Templates та помістіть туди шаблон BusinessCard.dotx", "Помилка");
                    return;
                }

                if (saveFileDialog1.ShowDialog() != DialogResult.OK)
                    return;

                string outputPath = saveFileDialog1.FileName;

                Microsoft.Office.Interop.Word.Application wordApp = new Microsoft.Office.Interop.Word.Application();
                wordApp.Visible = false;

                Microsoft.Office.Interop.Word.Document wordDoc = wordApp.Documents.Add(templatePath);

                SetBookmark(wordDoc, "FIO", fio);
                SetBookmark(wordDoc, "Position", position);
                SetBookmark(wordDoc, "Company", company);
                SetBookmark(wordDoc, "Phone", phone);
                SetBookmark(wordDoc, "Email", email);

                wordDoc.SaveAs2(outputPath);
                wordDoc.Close();
                wordApp.Quit();

                System.Runtime.InteropServices.Marshal.ReleaseComObject(wordDoc);
                System.Runtime.InteropServices.Marshal.ReleaseComObject(wordApp);

                MessageBox.Show($"Документ збережено: {outputPath}", "Успішно");

                if (MessageBox.Show("Відкрити документ?", "Відкрити", MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    System.Diagnostics.Process.Start(outputPath);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Помилка: {ex.Message}");
            }
        }

        private void SetBookmark(Microsoft.Office.Interop.Word.Document doc, string name, string value)
        {
            if (doc.Bookmarks.Exists(name))
            {
                doc.Bookmarks[name].Range.Text = value;
            }
        }

        private void Form1_Load(object sender, EventArgs e)
        {
            // Ініціалізація
        }
    }
}
