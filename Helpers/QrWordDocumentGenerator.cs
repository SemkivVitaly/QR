using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Word = Microsoft.Office.Interop.Word;

namespace QRPrint.Helpers
{
    /// <summary>Формирование Word-документа с QR по шаблону (логика из SaveData1 / WarehouseForm).</summary>
    public static class QrWordDocumentGenerator
    {
        public static void Generate(IWin32Window owner, string templatePath, string savePath, string actNumber, IList<string> serials)
        {
            if (serials == null || serials.Count == 0)
            {
                MessageBox.Show("Нет серийных номеров для генерации.", "Внимание",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            Word.Application wordApp = null;
            Word.Document finalDoc = null;
            Form ownerForm = owner as Form;

            try
            {
                if (ownerForm != null)
                    ownerForm.Cursor = Cursors.WaitCursor;

                wordApp = new Word.Application();
                wordApp.Visible = false;
                wordApp.Options.SmartCutPaste = false;

                finalDoc = wordApp.Documents.Add(templatePath);
                finalDoc.Content.Copy();

                string act = actNumber ?? "";

                string monthLabel = DateTime.Now.Month.ToString(CultureInfo.InvariantCulture);
                string yearLabel = DateTime.Now.Year.ToString(CultureInfo.InvariantCulture);

                int generated = 0;
                int blockIndex = 0;
                for (int i = 0; i < serials.Count; i++)
                {
                    string serial = serials[i]?.Trim();
                    if (string.IsNullOrEmpty(serial))
                        continue;

                    string tempImg = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".png");
                    QrCodeHelper.SaveQrCode(serial, tempImg);

                    Word.Range workRange;

                    if (blockIndex == 0)
                    {
                        workRange = finalDoc.Content;
                    }
                    else
                    {
                        var pasteRange = finalDoc.Content;
                        pasteRange.Collapse(Word.WdCollapseDirection.wdCollapseEnd);

                        pasteRange.Text = "\r";
                        pasteRange.Collapse(Word.WdCollapseDirection.wdCollapseEnd);

                        int start = pasteRange.Start;
                        pasteRange.Paste();
                        int end = finalDoc.Content.End;
                        workRange = finalDoc.Range(start, end);
                        RemoveLeadingParagraphFromPreviousLineIfAtPageStart(finalDoc, workRange);
                        RemoveLeadingEmptyParagraph(workRange);
                    }

                    var findObj = workRange.Find;
                    findObj.ClearFormatting();
                    findObj.Replacement.ClearFormatting();
                    findObj.Execute("№акт", ReplaceWith: act, Replace: Word.WdReplace.wdReplaceAll);

                    findObj.Execute("Серийный", ReplaceWith: serial, Replace: Word.WdReplace.wdReplaceAll);

                    findObj.Execute("мес", ReplaceWith: monthLabel, Replace: Word.WdReplace.wdReplaceAll);
                    findObj.Execute("год", ReplaceWith: yearLabel, Replace: Word.WdReplace.wdReplaceAll);

                    var findQr = workRange.Find;
                    findQr.ClearFormatting();
                    findQr.Text = "QR код";
                    if (findQr.Execute())
                    {
                        Word.Range rangeQr = findQr.Parent;
                        rangeQr.Text = "";
                        object linkToFile = false;
                        object saveWithDoc = true;
                        rangeQr.InlineShapes.AddPicture(tempImg, ref linkToFile, ref saveWithDoc);
                    }

                    if (File.Exists(tempImg))
                        File.Delete(tempImg);

                    generated++;
                    blockIndex++;
                }

                try
                {
                    var endRange = finalDoc.Content;
                    endRange.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
                    if (endRange.Start > 0)
                    {
                        endRange.MoveStart(Word.WdUnits.wdCharacter, -1);
                        string lastCh = endRange.Text ?? "";
                        if (lastCh.Length == 1 && (lastCh[0] == '\r' || lastCh[0] == '\n' || (int)lastCh[0] == 13 || (int)lastCh[0] == 10))
                            endRange.Text = "";
                    }
                }
                catch { }

                finalDoc.SaveAs2(savePath);

                MessageBox.Show(
                    "Сгенерировано QR-кодов: " + generated + " из " + serials.Count + "\n" +
                    "Файл сохранён: " + savePath,
                    "Успех", MessageBoxButtons.OK, MessageBoxIcon.Information);

                try
                {
                    System.Diagnostics.Process.Start(savePath);
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Не удалось автоматически открыть файл: " + ex.Message, "Внимание",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ошибка генерации документа: " + ex.Message, "Ошибка",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (ownerForm != null)
                    ownerForm.Cursor = Cursors.Default;

                if (finalDoc != null)
                {
                    finalDoc.Close(Word.WdSaveOptions.wdDoNotSaveChanges);
                    Marshal.ReleaseComObject(finalDoc);
                }

                if (wordApp != null)
                {
                    wordApp.Quit();
                    Marshal.ReleaseComObject(wordApp);
                }
            }
        }

        private static void RemoveLeadingEmptyParagraph(Word.Range workRange)
        {
            if (workRange == null || workRange.Start >= workRange.End) return;
            const int maxRemove = 20;
            for (int i = 0; i < maxRemove; i++)
            {
                if (workRange.Start >= workRange.End) return;
                var first = workRange.Duplicate;
                first.Collapse(Word.WdCollapseDirection.wdCollapseStart);
                first.MoveEnd(Word.WdUnits.wdCharacter, 1);
                string t = first.Text ?? "";
                if (t.Length != 1) return;
                char c = t[0];
                if (c != '\r' && c != '\n' && (int)c != 13 && (int)c != 10) return;
                first.Text = "";
            }
        }

        private static void RemoveLeadingParagraphFromPreviousLineIfAtPageStart(Word.Document doc, Word.Range workRange)
        {
            if (doc == null || workRange == null || workRange.Start <= 1 || workRange.Start >= workRange.End) return;
            try
            {
                var firstChar = workRange.Duplicate;
                firstChar.Collapse(Word.WdCollapseDirection.wdCollapseStart);
                firstChar.MoveEnd(Word.WdUnits.wdCharacter, 1);
                string firstText = firstChar.Text ?? "";
                if (firstText.Length != 1) return;
                char c = firstText[0];
                if (c != '\r' && c != '\n' && (int)c != 13 && (int)c != 10) return;

                var beforeRange = doc.Range(workRange.Start - 1, workRange.Start);
                string t = beforeRange.Text ?? "";
                if (t.Length != 1 || (t[0] != '\r' && t[0] != '\n' && (int)t[0] != 13 && (int)t[0] != 10)) return;
                int pageAtStart = (int)workRange.Information[Word.WdInformation.wdActiveEndPageNumber];
                var prevRange = doc.Range(workRange.Start - 1, workRange.Start - 1);
                int pageBefore = (int)prevRange.Information[Word.WdInformation.wdActiveEndPageNumber];
                if (pageAtStart > pageBefore) return;
                beforeRange.Text = "";
            }
            catch { }
        }
    }
}
