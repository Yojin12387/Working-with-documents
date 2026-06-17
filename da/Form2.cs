using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Microsoft.Office.Interop.Word;

namespace da
{
    public partial class Form2 : Form
    {
        private string wordFilePath;
        private string anotherWordFilePath;

        public Form2()
        {
            InitializeComponent();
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
                        // Заполняем первую таблицу
                        Table table = wordDoc.Tables[1]; // Получаем первую таблицу

                        table.Cell(7, 1).Range.Font.Bold = 0; // Ячейка 7,1
                        table.Cell(7, 1).Range.Font.Underline = 0; // Ячейка 7,1

                        // Получаем значения из комбобоксов
                        string value1 = comboBox1.SelectedItem?.ToString();
                        string value2 = comboBox2.SelectedItem?.ToString();
                        string value3 = comboBox3.SelectedItem?.ToString();
                        string value4 = comboBox4.SelectedItem?.ToString();
                        string selectedFacultyName = comboBox5.SelectedItem?.ToString();

                        // Заполняем ячейки первой таблицы
                        table.Cell(1, 2).Range.Text = value1 ?? ""; // Ячейка 1,2
                        table.Cell(3, 2).Range.Text = value2 ?? ""; // Ячейка 3,2

                        // Проверяем длину value3 и переносим текст, если необходимо
                        if (!string.IsNullOrEmpty(value3))
                        {
                            if (value3.Length > 34)
                            {
                                table.Cell(4, 2).Range.Text = value3.Substring(0, 34); // Первая часть в ячейке 4,2
                                table.Cell(5, 1).Range.Text = value3.Substring(34); // Остальная часть в ячейке 5,1
                            }
                            else
                            {
                                table.Cell(4, 2).Range.Text = value3; // Если меньше 34 символов, вставляем в ячейку 4,2
                                table.Cell(5, 1).Range.Text = ""; // Очищаем ячейку 5,1
                            }
                        }
                        else
                        {
                            table.Cell(4, 2).Range.Text = ""; // Если value3 пустое, очищаем ячейку 4,2
                            table.Cell(5, 1).Range.Text = ""; // Очищаем ячейку 5,1
                        }

                        table.Cell(6, 2).Range.Text = value4 ?? ""; // Ячейка 6,2

                        // Записываем выбранную дату из первого тайм-пикера в ячейку 7, 2
                        table.Cell(7, 2).Range.Text = dateTimePicker1.Value.ToString("dd.MM.yyyy"); // Формат даты

                        // Записываем выбранную дату из второго тайм-пикера в ячейку 7, 4
                        table.Cell(7, 4).Range.Text = dateTimePicker2.Value.ToString("dd.MM.yyyy"); // Формат даты

                        // Записываем текст из textBox1 в ячейку 8, 2
                        table.Cell(8, 2).Range.Text = textBox1.Text; // Запись текста в ячейку 8,2

                        // Обновляем вторую таблицу на основе выбранного факультета
                        Microsoft.Office.Interop.Word.Application wordAppForTables = new Microsoft.Office.Interop.Word.Application();

                        // Определяем относительный путь к файлу ПК2
                        string relativePathPC2 = @"БД\ПК2.docx";
                        string fullPathPC2 = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, relativePathPC2);

                        // Открываем документ Word для ПК2
                        Microsoft.Office.Interop.Word.Document wordDocForTables = wordAppForTables.Documents.Open(fullPathPC2);
                        Microsoft.Office.Interop.Word.Table tableToInsert = null;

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
                            // Копируем данные из первых двух колонок, начиная с третьей строки
                            for (int row = 3; row <= tableToInsert.Rows.Count; row++)
                            {
                                for (int col = 1; col <= 2; col++)
                                {
                                    string cellText = tableToInsert.Cell(row, col).Range.Text.Trim();

                                    // Проверяем, хватает ли строк в целевой таблице
                                    int targetRowCount = wordDoc.Tables[2].Rows.Count;
                                    if (targetRowCount < row)
                                    {
                                        // Добавляем новую строку, если не хватает
                                        wordDoc.Tables[2].Rows.Add();
                                    }

                                    // Записываем текст в целевую таблицу
                                    wordDoc.Tables[2].Cell(row, col).Range.Text = cellText;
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
                        wordAppForTables.Quit();

                        // Сохраняем изменения в первой таблице
                        wordDoc.Save();
                        MessageBox.Show("Данные успешно вставлены.");
                    }
                    else
                    {
                        MessageBox.Show("В документе недостаточно таблиц.");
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
            else
            {
                MessageBox.Show("Сначала выберите файл Word.");
            }
        }


        private void Form2_Load(object sender, EventArgs e)
        {
            // Создаем экземпляр приложения Word
            Microsoft.Office.Interop.Word.Application wordApp = new Microsoft.Office.Interop.Word.Application();

            // Определяем относительные пути к файлам
            string relativePathPC2 = @"БД\ПК2.docx";
            string relativePathFIO = @"БД\ФИО.docx";
            string relativePathSpecialty = @"БД\специальность.docx"; // Файл для специальностей
            string relativePathPM = @"БД\ПМ.docx"; // Файл для ПМ
            string relativePathGroup = @"БД\группа.docx"; // Файл для групп

            // Полные пути к файлам
            string fullPathPC2 = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, relativePathPC2);
            string fullPathFIO = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, relativePathFIO);
            string fullPathSpecialty = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, relativePathSpecialty);
            string fullPathPM = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, relativePathPM);
            string fullPathGroup = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, relativePathGroup);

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

            // Закрываем приложение Word
            wordApp.Quit();
        }

        private void comboBox1_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        private void comboBox4_SelectedIndexChanged(object sender, EventArgs e)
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

        private void label8_Click(object sender, EventArgs e)
        {

        }
    }
}



