using System;
using System.Collections.Generic;
using System.Data;
using System.IO;
using System.Linq;
using System.Windows.Forms;
using QRPrint.Helpers;

namespace QRPrint
{
    public partial class Form1 : Form
    {
        private readonly DataTable _serialTable = new DataTable();

        public Form1()
        {
            InitializeComponent();
            _serialTable.Columns.Add("Серийный номер", typeof(string));
            dgvSerials.DataSource = _serialTable;
        }

        private void btnLoadSn_Click(object sender, EventArgs e)
        {
            using (var ofd = new OpenFileDialog())
            {
                ofd.Title = "Выберите Excel-файл с серийными номерами (столбец A)";
                ofd.Filter = "Excel|*.xlsx;*.xls|Все файлы|*.*";
                if (ofd.ShowDialog() != DialogResult.OK)
                    return;

                try
                {
                    Cursor = Cursors.WaitCursor;
                    List<string> serials = ExcelSerialReader.ReadSerialsFromFirstColumn(ofd.FileName);
                    _serialTable.Rows.Clear();
                    foreach (string s in serials)
                        _serialTable.Rows.Add(s);

                    MessageBox.Show(
                        "Загружено серийных номеров: " + serials.Count,
                        "Готово",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information);
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Не удалось прочитать Excel: " + ex.Message, "Ошибка",
                        MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
                finally
                {
                    Cursor = Cursors.Default;
                }
            }
        }

        private void btnGenerateQr_Click(object sender, EventArgs e)
        {
            var serials = _serialTable.Rows.Cast<DataRow>()
                .Select(r => r["Серийный номер"]?.ToString())
                .Where(s => !string.IsNullOrWhiteSpace(s))
                .Select(s => s.Trim())
                .ToList();

            if (serials.Count == 0)
            {
                MessageBox.Show("Сначала загрузите серийные номера из Excel или добавьте строки в таблицу.",
                    "Внимание", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            string templatePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Template.docx");

            if (!File.Exists(templatePath))
            {
                MessageBox.Show(
                    "Файл шаблона 'Template.docx' не найден в папке с программой.\n\n" +
                    "Укажите файл-шаблон Word. Он будет скопирован в папку с программой для дальнейшего использования.",
                    "Шаблон не найден",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);

                using (var ofd = new OpenFileDialog())
                {
                    ofd.Title = "Выберите файл-шаблон Word (.docx)";
                    ofd.Filter = "Документы Word (*.docx)|*.docx|Все файлы (*.*)|*.*";
                    if (ofd.ShowDialog() != DialogResult.OK)
                        return;

                    try
                    {
                        File.Copy(ofd.FileName, templatePath, true);
                        MessageBox.Show("Шаблон сохранён. Он будет использоваться автоматически.", "Успех",
                            MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show("Не удалось скопировать шаблон: " + ex.Message, "Ошибка",
                            MessageBoxButtons.OK, MessageBoxIcon.Error);
                        return;
                    }
                }
            }

            string savePath;
            using (var sfd = new SaveFileDialog())
            {
                sfd.Title = "Сохранить документ с QR-кодами как…";
                sfd.Filter = "Документы Word (*.docx)|*.docx";
                string act = SanitizeFileNamePart(txtActNumber.Text);
                sfd.FileName = string.IsNullOrEmpty(act) ? "QR_labels.docx" : $"Акт_№{act}_QR.docx";
                if (sfd.ShowDialog() != DialogResult.OK)
                    return;
                savePath = sfd.FileName;
            }

            string actNumber = txtActNumber.Text?.Trim() ?? "";
            QrWordDocumentGenerator.Generate(this, templatePath, savePath, actNumber, serials);
        }

        private static string SanitizeFileNamePart(string name)
        {
            if (string.IsNullOrWhiteSpace(name))
                return "";
            foreach (char c in Path.GetInvalidFileNameChars())
                name = name.Replace(c, '_');
            return name.Trim();
        }
    }
}
