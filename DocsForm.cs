using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using MySql.Data.MySqlClient;
using Aspose.Cells;
using Aspose.Pdf;
using Aspose.Words;

namespace IS_Railway_Station_BI50_1_23
{
    public partial class DocsForm : Form
    {
        private DataTable dt = new DataTable();
        public DocsForm()
        {
            InitializeComponent();
        }


        private void LoadDataFromDB()
        {
            DataBase db = new DataBase();
            MySqlDataAdapter adapter = new MySqlDataAdapter();

            try
            {
                db.openConnection();

                MySqlCommand cmd = new MySqlCommand(
                    "SELECT * FROM `rabotniki`",
                    db.getConnection()
                );

                adapter.SelectCommand = cmd;
                adapter.Fill(dt);

                db.closeConnection();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка при загрузке данных из БД: {ex.Message}",
                    "Ошибка!", MessageBoxButtons.OK, MessageBoxIcon.Error);
                db.closeConnection();
            }
        }



        public class DataBase
        {
            private MySqlConnection connection = new MySqlConnection(
                "server=localhost;port=3306;username=root;password=;database=railway_station"
            );

            public MySqlConnection getConnection()
            {
                return connection;
            }

            public void openConnection()
            {
                try
                {
                    if (connection.State == System.Data.ConnectionState.Closed)
                    {
                        connection.Open();
                    }
                }
                catch (MySqlException ex)
                {
                    throw new Exception($"Ошибка подключения к БД: {ex.Message}");
                }
            }

            public void closeConnection()
            {
                try
                {
                    if (connection.State == System.Data.ConnectionState.Open)
                    {
                        connection.Close();
                    }
                }
                catch (MySqlException ex)
                {
                    throw new Exception($"Ошибка закрытия соединения: {ex.Message}");
                }
            }

            public bool IsConnectionOpen()
            {
                return connection.State == System.Data.ConnectionState.Open;
            }
        }

        // Кнопка: Excel отчёт
        private void ExcelButtonClick(object sender, EventArgs e)
        {
            if (dt.Rows.Count == 0)
            {
                MessageBox.Show("Нет данных для экспорта", "Информация",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            SaveFileDialog saveDialog = new SaveFileDialog();
            saveDialog.Filter = "Excel Files|*.xlsx";
            saveDialog.FileName = $"Железнодорожная_пассажирская_станция_Отчет_{DateTime.Now:yyyyMMdd_HHmmss}.xlsx";

            if (saveDialog.ShowDialog() == DialogResult.OK)
            {
                try
                {
                    Workbook wb = new Workbook();
                    Worksheet sheet = wb.Worksheets[0];

                    // Заголовки с форматированием
                    Aspose.Cells.Style headerStyle = wb.CreateStyle();
                    headerStyle.Font.IsBold = true;
                    headerStyle.ForegroundColor = System.Drawing.Color.LightGray;
                    headerStyle.Pattern = BackgroundType.Solid;

                    for (int col = 0; col < dt.Columns.Count; col++)
                    {
                        Aspose.Cells.Cell cell = sheet.Cells[0, col];
                        cell.PutValue(dt.Columns[col].ColumnName);
                        cell.SetStyle(headerStyle);
                    }

                    // Данные
                    for (int row = 0; row < dt.Rows.Count; row++)
                    {
                        for (int col = 0; col < dt.Columns.Count; col++)
                        {
                            sheet.Cells[row + 1, col].PutValue(dt.Rows[row][col].ToString());
                        }
                    }

                    // Автонастройка ширины столбцов
                    sheet.AutoFitColumns();
                    wb.Save(saveDialog.FileName, Aspose.Cells.SaveFormat.Xlsx);

                    MessageBox.Show($"Отчет успешно сохранен!\n{saveDialog.FileName}",
                                  "Успех", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"Ошибка при создании Excel: {ex.Message}",
                        "Ошибка!", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }


        // Кнопка: Word отчёт
        private void WordButtonClick(object sender, EventArgs e)
        {
            if (dt.Rows.Count == 0)
            {
                MessageBox.Show("Нет данных для экспорта", "Информация",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            SaveFileDialog saveDialog = new SaveFileDialog();
            saveDialog.Filter = "Word Files|*.docx";
            saveDialog.FileName = $"Железнодорожная_пассажирская_станция_Отчет_{DateTime.Now:yyyyMMdd_HHmmss}.docx";

            if (saveDialog.ShowDialog() == DialogResult.OK)
            {
                try
                {
                    var doc = new Aspose.Words.Document();
                    var builder = new DocumentBuilder(doc);

                    // Заголовок документа
                    builder.Font.Size = 16;
                    builder.Font.Bold = true;
                    builder.Writeln("Отчет по работникам железнодорожной станции");
                    builder.Font.Size = 12;
                    builder.Font.Bold = false;
                    builder.Writeln($"Дата формирования: {DateTime.Now:dd.MM.yyyy HH:mm}");
                    builder.Writeln();

                    // Создаем таблицу
                    Aspose.Words.Tables.Table table = builder.StartTable();

                    // Заголовки таблицы
                    foreach (DataColumn col in dt.Columns)
                    {
                        builder.InsertCell();
                        builder.Font.Bold = true;
                        builder.Font.Color = System.Drawing.Color.White;
                        builder.CellFormat.Shading.BackgroundPatternColor = System.Drawing.Color.Gray;
                        builder.Write(col.ColumnName);
                    }
                    builder.EndRow();

                    // Данные таблицы
                    foreach (DataRow row in dt.Rows)
                    {
                        foreach (var item in row.ItemArray)
                        {
                            builder.InsertCell();
                            builder.Font.Bold = false;
                            builder.Font.Color = System.Drawing.Color.Black;
                            builder.CellFormat.Shading.BackgroundPatternColor = System.Drawing.Color.White;
                            builder.Write(item.ToString());
                        }
                        builder.EndRow();
                    }

                    builder.EndTable();

                    // Автонастройка ширины таблицы
                    table.AutoFit(Aspose.Words.Tables.AutoFitBehavior.AutoFitToWindow);

                    doc.Save(saveDialog.FileName);

                    MessageBox.Show($"Word отчёт успешно создан!\nФайл: {saveDialog.FileName}",
                        "Успех", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"Ошибка при создании Word: {ex.Message}",
                        "Ошибка!", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        // Кнопка: PDF отчёт
        private void PDFButtonClick(object sender, EventArgs e)
        {
            if (dt.Rows.Count == 0)
            {
                MessageBox.Show("Нет данных для экспорта", "Информация",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            SaveFileDialog saveDialog = new SaveFileDialog();
            saveDialog.Filter = "PDF Files|*.pdf";
            saveDialog.FileName = $"Железнодорожная_пассажирская_станция_Отчет_{DateTime.Now:yyyyMMdd_HHmmss}.pdf";

            if (saveDialog.ShowDialog() == DialogResult.OK)
            {
                try
                {
                    // Сначала создаем Word документ
                    var wordDoc = new Aspose.Words.Document();
                    var builder = new DocumentBuilder(wordDoc);

                    // Заголовок
                    builder.Font.Size = 16;
                    builder.Font.Bold = true;
                    builder.ParagraphFormat.Alignment = Aspose.Words.ParagraphAlignment.Center;
                    builder.Writeln("Отчет по работникам железнодорожной станции");

                    builder.Font.Size = 12;
                    builder.Font.Bold = false;
                    builder.Writeln($"Дата формирования: {DateTime.Now:dd.MM.yyyy HH:mm}");
                    builder.Writeln();

                    // Таблица
                    Aspose.Words.Tables.Table table = builder.StartTable();

                    // Заголовки
                    foreach (DataColumn col in dt.Columns)
                    {
                        builder.InsertCell();
                        builder.Font.Bold = true;
                        builder.Font.Color = System.Drawing.Color.White;
                        builder.CellFormat.Shading.BackgroundPatternColor = System.Drawing.Color.Gray;
                        builder.Write(col.ColumnName);
                    }
                    builder.EndRow();

                    // Данные
                    foreach (DataRow row in dt.Rows)
                    {
                        foreach (var item in row.ItemArray)
                        {
                            builder.InsertCell();
                            builder.Font.Bold = false;
                            builder.Font.Color = System.Drawing.Color.Black;
                            builder.CellFormat.Shading.BackgroundPatternColor = System.Drawing.Color.White;
                            builder.Write(item?.ToString() ?? "");
                        }
                        builder.EndRow();
                    }

                    builder.EndTable();
                    table.AutoFit(Aspose.Words.Tables.AutoFitBehavior.AutoFitToWindow);

                    // Сохраняем как PDF
                    wordDoc.Save(saveDialog.FileName, Aspose.Words.SaveFormat.Pdf);

                    MessageBox.Show($"PDF отчёт успешно создан!\nФайл: {saveDialog.FileName}",
                        "Успех", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"Ошибка при создании PDF: {ex.Message}",
                        "Ошибка!", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }
        // Кнопка обновления данных из БД
        private void UpdateButtonClick(object sender, EventArgs e)
        {
            dt.Clear();
            LoadDataFromDB();
            MessageBox.Show("Данные обновлены из БД", "Информация",
                MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
    }
}
