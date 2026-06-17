using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using Microsoft.Office.Interop.Word;

namespace da
{
    public partial class Form3 : Form
    {
        private string wordFilePath;
        public Form3()
        {
            InitializeComponent();
        }

        private void comboBox8_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        private void comboBox1_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        private void button1_Click(object sender, EventArgs e)
        {
            using (OpenFileDialog openFileDialog = new OpenFileDialog())
            {
                openFileDialog.InitialDirectory = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "шаблоны");

                openFileDialog.Filter = "\"Word Files (*.RTF)|*.RTF|All Files (*.*)|*.*";
                openFileDialog.Title = "Выберите файл Word";

                if (openFileDialog.ShowDialog() == DialogResult.OK)
                {
                    string originalFilePath = openFileDialog.FileName; // Сохраняем путь к исходному файлу
                    MessageBox.Show("Выбран файл: " + originalFilePath);

                    // Открываем форму для ввода имени файла
                    using (Form5 inputForm = new Form5())
                    {
                        if (inputForm.ShowDialog() == DialogResult.OK)
                        {
                            string newFileName = inputForm.FileName + ".RTF"; // Добавляем расширение
                            string documentsPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Документы"); // Путь к папке "Документы" в проекте
                            wordFilePath = Path.Combine(documentsPath, newFileName); // Создаем полный путь для нового файла

                            // Проверяем, существует ли уже файл с таким именем
                            if (File.Exists(wordFilePath))
                            {
                                var result = MessageBox.Show("Файл с таким именем уже существует. Перезаписать?", "Подтверждение", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
                                if (result == DialogResult.No)
                                {
                                    return; // Выход из метода, если пользователь не хочет перезаписывать
                                }
                            }

                            // Проверяем, существует ли папка "Документы", если нет, создаем
                            if (!Directory.Exists(documentsPath))
                            {
                                Directory.CreateDirectory(documentsPath);
                            }

                            // Копируем файл
                            File.Copy(originalFilePath, wordFilePath, true); // true перезаписывает файл, если он существует

                            MessageBox.Show("Создана копия файла: " + wordFilePath);
                        }
                    }
                }
            }
        }

        private void button2_Click(object sender, EventArgs e)
        {
            if (!string.IsNullOrEmpty(wordFilePath))
            {
                Microsoft.Office.Interop.Word.Application wordApp = null;
                Microsoft.Office.Interop.Word.Document wordDoc = null;

                try
                {
                    wordApp = new Microsoft.Office.Interop.Word.Application();
                    wordDoc = wordApp.Documents.Open(wordFilePath);

                    // Проверяем, есть ли таблицы в документе
                    if (wordDoc.Tables.Count > 1) // Убедитесь, что есть как минимум 2 таблицы
                    {


                        // Заполняем вторую таблицу
                        Table table = wordDoc.Tables[1]; // Получаем вторую таблицу

                        // Получаем значения из комбобоксов
                        string value1 = comboBox1.SelectedItem?.ToString(); // 1 комбобокс
                        string value2 = comboBox2.SelectedItem?.ToString(); // 2 комбобокс
                        string value3 = comboBox3.SelectedItem?.ToString(); // 3 комбобокс
                        string value4 = comboBox4.SelectedItem?.ToString(); // 4 комбобокс
                        string value5 = comboBox7.SelectedItem?.ToString(); // 4 комбобокс
                        string selectedFacultyName = comboBox5.SelectedItem?.ToString(); // 5 комбобокс
                        string selectedOKName = comboBox6.SelectedItem?.ToString(); // 6 комбобокс

                        // Заполняем ячейки второй таблицы
                        // Заполняем ячейки второй таблицы
                        table.Cell(1, 2).Range.Text = value1 ?? ""; // Ячейка 2,2
                        table.Cell(2, 2).Range.Text = value2 ?? ""; // Ячейка 3,2
                        table.Cell(5, 1).Range.Text = value3 ?? ""; // Ячейка 5,1
                        table.Cell(3, 4).Range.Text = value4 ?? ""; // Ячейка 4,4
                        table.Cell(3, 2).Range.Text = value5 ?? ""; // Ячейка 4,2
                        string textBoxValue = textBox1.Text ?? "";
                        if (textBoxValue.Length > 72)
                        {
                            table.Cell(6, 2).Range.Text = textBoxValue ?? ""; // Ячейка 3,2
                            table.Cell(7, 1).Range.Text = textBoxValue ?? ""; // Ячейка 5,1
                            table.Cell(6, 2).Range.Text = textBoxValue.Substring(0, 72); // Ячейка 6,2
                            table.Cell(7, 1).Range.Text = textBoxValue.Substring(72); // Ячейка 7,1
                        }
                        else
                        {
                            table.Cell(6, 2).Range.Text = textBoxValue ?? ""; // Ячейка 3,2
                            table.Cell(7, 1).Range.Text = textBoxValue ?? ""; // Ячейка 5,1
                            table.Cell(6, 2).Range.Text = textBoxValue; // Ячейка 6,2
                        }


                        table.Cell(8, 2).Range.Text = dateTimePicker1.Value.ToString("dd.MM.yyyy"); // Ячейка 8,2
                        table.Cell(8, 4).Range.Text = dateTimePicker2.Value.ToString("dd.MM.yyyy"); // Ячейка 8,4
                                                                                                    // Обновляем таблицу на основе выбранного факультета
                                                                                                    // Обновляем таблицу на основе выбранного факультета
                                                                                                    // Обновляем таблицу на основе выбранного факультета
                        string relativePathPC2 = @"БД\ПК2.docx";
                        string fullPathPC2 = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, relativePathPC2);
                        Microsoft.Office.Interop.Word.Document wordDocForTables = wordApp.Documents.Open(fullPathPC2);
                        Table tableToInsert = null;

                        for (int i = 1; i <= wordDocForTables.Tables.Count; i++)
                        {
                            if (wordDocForTables.Tables[i].Cell(1, 1).Range.Text.Trim() == selectedFacultyName)
                            {
                                tableToInsert = wordDocForTables.Tables[i];
                                break;
                            }
                        }

                        if (tableToInsert != null)
                        {
                            // Подсчитываем количество строк в таблице-источнике, начиная с третьей строки
                            int sourceRowCount = tableToInsert.Rows.Count - 2; // Учитываем, что начинаем с 3-й строки

                            // Убедимся, что в целевой таблице достаточно строк
                            int targetRowCount = wordDoc.Tables[3].Rows.Count;
                            while (targetRowCount < sourceRowCount + 1) // Увеличиваем на 1, чтобы учесть 2-ю строку
                            {
                                wordDoc.Tables[3].Rows.Add();
                                targetRowCount++;
                            }

                            // Копируем данные из первых двух колонок, начиная с третьей строки
                            for (int row = 3; row <= tableToInsert.Rows.Count; row++)
                            {
                                for (int col = 1; col <= 2; col++)
                                {
                                    string cellText = tableToInsert.Cell(row, col).Range.Text.Trim();
                                    wordDoc.Tables[3].Cell(row - 1, col).Range.Text = cellText; // Записываем текст во 2-ю строку
                                }
                            }

                            // Сохраняем изменения
                            wordDoc.Save();
                            MessageBox.Show("Таблица успешно обновлена.");
                        }
                        else
                        {
                            MessageBox.Show("Не удалось найти таблицу, соответствующую выбранной надписи.");
                        }




                        // Закрываем документ с таблицами
                        wordDocForTables.Close(false);

                        string relativePathOK = @"БД\ОК.docx";
                        string fullPathOK = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, relativePathOK);
                        Microsoft.Office.Interop.Word.Document wordDocForOK = wordApp.Documents.Open(fullPathOK);
                        Table tableToInsertOK = null;

                        for (int i = 1; i <= wordDocForOK.Tables.Count; i++)
                        {
                            if (wordDocForOK.Tables[i].Cell(2, 1).Range.Text.Trim().Length >= 5 &&
                                wordDocForOK.Tables[i].Cell(2, 1).Range.Text.Trim().Substring(0, 5) == selectedOKName.Substring(0, 5))
                            {
                                tableToInsertOK = wordDocForOK.Tables[i];
                                break;
                            }
                        }

                        if (tableToInsertOK != null)
                        {
                            // Копируем данные из первых двух колонок, начиная со 2-й строки
                            for (int row = 3; row <= tableToInsertOK.Rows.Count; row++)
                            {
                                for (int col = 1; col <= 2; col++)
                                {
                                    string cellText = tableToInsertOK.Cell(row, col).Range.Text.Trim();
                                    if (wordDoc.Tables[2].Rows.Count < (row)) // Увеличиваем на 1 для вставки
                                    {
                                        wordDoc.Tables[2].Rows.Add();
                                    }
                                    wordDoc.Tables[2].Cell(row, col).Range.Text = cellText; // Вставляем в строку row - 1
                                }
                            }

                            // Сохраняем изменения
                            wordDoc.Save();
                            MessageBox.Show("Данные из ОК успешно вставлены.");
                        }
                        else
                        {
                            MessageBox.Show("Не удалось найти таблицу, соответствующую выбранной надписи в ОК.");
                        }
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Ошибка: " + ex.Message);
                }
                finally
                {
                    // Закрываем документ и приложение
                    if (wordDoc != null)
                    {
                        wordDoc.Close(false); // Закрываем без сохранения
                    }
                    if (wordApp != null)
                    {
                        wordApp.Quit();
                    }
                }
            }
        }







        private void Form3_Load(object sender, EventArgs e)
        {
            // Создаем экземпляр приложения Word
            Microsoft.Office.Interop.Word.Application wordApp = new Microsoft.Office.Interop.Word.Application();

            // Определяем относительные пути к файлам
            string relativePathPC2 = @"БД\ПК2.docx";
            string relativePathFIO = @"БД\ФИО.docx";
            string relativePathSpecialty = @"БД\специальность.docx"; // Файл для специальностей
            string relativePathPM = @"БД\ПМ.docx"; // Файл для ПМ
            string relativePathGroup = @"БД\группа.docx"; // Файл для групп
            string relativePathOK = @"БД\ОК.docx"; // Файл для ОК

            // Полные пути к файлам
            string fullPathPC2 = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, relativePathPC2);
            string fullPathFIO = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, relativePathFIO);
            string fullPathSpecialty = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, relativePathSpecialty);
            string fullPathPM = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, relativePathPM);
            string fullPathGroup = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, relativePathGroup);
            string fullPathOK = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, relativePathOK); // Полный путь к ОК

            // Открываем документ Word для ПК2
            Microsoft.Office.Interop.Word.Document wordDocPC2 = wordApp.Documents.Open(fullPathPC2);

            // Перебираем все таблицы в документе ПК2
            for (int i = 1; i <= wordDocPC2.Tables.Count; i++)
            {
                // Получаем ячейку (3,1) из текущей таблицы
                Microsoft.Office.Interop.Word.Cell cell = wordDocPC2.Tables[i].Cell(1, 1);
                string facultyName = cell.Range.Text.Trim();

                // Добавляем надпись в комбобокс
                comboBox5.Items.Add(facultyName);
            }

            // Убедитесь, что в комбобоксе есть элементы
            if (comboBox5.Items.Count > 0)
            {
                comboBox5.SelectedIndex = 0;
            }

            // Закрываем документ для ПК2
            wordDocPC2.Close(false);

            // Загружаем ФИО
            if (File.Exists(fullPathFIO))
            {
                Microsoft.Office.Interop.Word.Document wordDocFIO = wordApp.Documents.Open(fullPathFIO);
                foreach (Microsoft.Office.Interop.Word.Paragraph paragraph in wordDocFIO.Paragraphs)
                {
                    string fullName = paragraph.Range.Text.Trim();
                    if (!string.IsNullOrEmpty(fullName) && !fullName.EndsWith("\u0007"))
                    {
                        comboBox1.Items.Add(fullName);
                    }
                }
                if (comboBox1.Items.Count > 0)
                {
                    comboBox1.SelectedIndex = 0;
                }
                wordDocFIO.Close(false);
            }
            else
            {
                MessageBox.Show("Файл не найден: " + fullPathFIO);
            }

            // Загружаем специальности
            if (File.Exists(fullPathSpecialty))
            {
                Microsoft.Office.Interop.Word.Document wordDocSpecialty = wordApp.Documents.Open(fullPathSpecialty);
                foreach (Microsoft.Office.Interop.Word.Paragraph paragraph in wordDocSpecialty.Paragraphs)
                {
                    string specialty = paragraph.Range.Text.Trim();
                    if (!string.IsNullOrEmpty(specialty) && !specialty.EndsWith("\u0007"))
                    {
                        comboBox2.Items.Add(specialty);
                    }
                }
                if (comboBox2.Items.Count > 0)
                {
                    comboBox2.SelectedIndex = 0;
                }
                wordDocSpecialty.Close(false);
            }
            else
            {
                MessageBox.Show("Файл не найден: " + fullPathSpecialty);
            }

            // Загружаем ПМ
            if (File.Exists(fullPathPM))
            {
                Microsoft.Office.Interop.Word.Document wordDocPM = wordApp.Documents.Open(fullPathPM);
                foreach (Microsoft.Office.Interop.Word.Paragraph paragraph in wordDocPM.Paragraphs)
                {
                    string pm = paragraph.Range.Text.Trim();
                    if (!string.IsNullOrEmpty(pm) && !pm.EndsWith("\u0007"))
                    {
                        comboBox3.Items.Add(pm);
                    }
                }
                if (comboBox3.Items.Count > 0)
                {
                    comboBox3.SelectedIndex = 0;
                }
                wordDocPM.Close(false);
            }
            else
            {
                MessageBox.Show("Файл не найден: " + fullPathPM);
            }

            // Загружаем группы
            if (File.Exists(fullPathGroup))
            {
                Microsoft.Office.Interop.Word.Document wordDocGroup = wordApp.Documents.Open(fullPathGroup);
                foreach (Microsoft.Office.Interop.Word.Paragraph paragraph in wordDocGroup.Paragraphs)
                {
                    string group = paragraph.Range.Text.Trim();
                    if (!string.IsNullOrEmpty(group) && !group.EndsWith("\u0007"))
                    {
                        comboBox4.Items.Add(group);
                    }
                }
                if (comboBox4.Items.Count > 0)
                {
                    comboBox4.SelectedIndex = 0;
                }
                wordDocGroup.Close(false);
            }
            else
            {
                MessageBox.Show("Файл не найден: " + fullPathGroup);
            }

            // Загружаем ОК
            if (File.Exists(fullPathOK))
            {
                Microsoft.Office.Interop.Word.Document wordDocOK = wordApp.Documents.Open(fullPathOK);

                // Проверяем количество таблиц
                if (wordDocOK.Tables.Count == 0)
                {
                    MessageBox.Show("В документе 'ОК' нет таблиц.");
                    return;
                }

                // Перебираем все таблицы в документе ОК
                for (int i = 1; i <= wordDocOK.Tables.Count; i++)
                {
                    // Проверяем, что в таблице есть хотя бы 3 строки
                    if (wordDocOK.Tables[i].Rows.Count < 2)
                    {
                        MessageBox.Show($"Таблица {i} содержит менее 3 строк.");
                        continue; // Переходим к следующей таблице
                    }

                    // Получаем ячейку (3, 1) текущей таблицы
                    // Получаем ячейку (2, 1) текущей таблицы
                    Microsoft.Office.Interop.Word.Cell cell = wordDocOK.Tables[i].Cell(2, 1);
                    string okItem = cell.Range.Text.Trim();

                    // Проверяем, что ячейка не пуста
                    if (!string.IsNullOrEmpty(okItem))
                    {
                        comboBox6.Items.Add(okItem);
                    }
                    else
                    {
                        MessageBox.Show($"Ячейка (2, 1) таблицы {i} пуста.");
                    }
                }

                // Убедитесь, что в комбобоксе есть элементы
                if (comboBox6.Items.Count > 0)
                {
                    comboBox6.SelectedIndex = 0;
                }
                else
                {
                    MessageBox.Show("В комбобокс не добавлено ни одного элемента из ОК.");
                }

                wordDocOK.Close(false);
            }
            else
            {
                MessageBox.Show("Файл не найден: " + fullPathOK);
            }

            // Закрываем приложение Word
            wordApp.Quit();

        }

        private void label7_Click(object sender, EventArgs e)
        {

        }

        private void label6_Click(object sender, EventArgs e)
        {

        }

        private void label5_Click(object sender, EventArgs e)
        {

        }

        private void button3_Click(object sender, EventArgs e)
        {
            // Создаем новый экземпляр Form1
            Form6 form6 = new Form6();

            // Скрываем текущую форму (если нужно)
            this.Hide();

            // Показываем Form1
            form6.Show();

            // Или, если хотите, чтобы Form1 был модальным
            // form1.ShowDialog();
        }

        private void label11_Click(object sender, EventArgs e)
        {

        }

        private void label10_Click(object sender, EventArgs e)
        {

        }

        private void comboBox7_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        private void comboBox3_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        private void pictureBox1_Click(object sender, EventArgs e)
        {

        }

        private void comboBox5_SelectedIndexChanged(object sender, EventArgs e)
        {

        }
    }
}
