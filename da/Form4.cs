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
using static System.Windows.Forms.VisualStyles.VisualStyleElement;

namespace da
{

    public partial class Form4 : Form
    {
        private string wordFilePath;
        public Form4()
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
                    if (wordDoc.Tables.Count >= 1) // Убедитесь, что есть как минимум 1 таблица
                    {
                        // Заполняем первую таблицу
                        Table table = wordDoc.Tables[1];
                        // Очищаем ячейки
                        table.Cell(5, 2).Range.Font.Bold = 0; // Ячейка 5,2
                        table.Cell(5, 2).Range.Font.Underline = 0; // Ячейка 5,2
                        table.Cell(5, 2).Range.Text = ""; // Ячейка 5,2
                        table.Cell(6, 2).Range.Font.Bold = 0; // Ячейка 6,2
                        table.Cell(6, 2).Range.Font.Underline = 0; // Ячейка 6,2
                        table.Cell(6, 2).Range.Text = ""; // Ячейка 6,2
                        table.Cell(7, 2).Range.Font.Bold = 0; // Ячейка 7,2
                        table.Cell(7, 2).Range.Font.Underline = 0; // Ячейка 7,2
                        table.Cell(7, 2).Range.Text = ""; // Ячейка 7,2
                        table.Cell(7, 4).Range.Font.Bold = 0; // Ячейка 7,4
                        table.Cell(7, 4).Range.Font.Underline = 0; // Ячейка 7,4
                        table.Cell(7, 4).Range.Text = ""; // Ячейка 7,4
                        table.Cell(8, 2).Range.Font.Bold = 0; // Ячейка 8,2
                        table.Cell(8, 2).Range.Font.Underline = 0; // Ячейка 8,2
                        table.Cell(8, 2).Range.Text = ""; // Ячейка 8,2
                        table.Cell(9, 1).Range.Font.Bold = 0; // Ячейка 9,1
                        table.Cell(9, 1).Range.Font.Underline = 0; // Ячейка 9,1
                        table.Cell(9, 1).Range.Text = ""; // Ячейка 9,1
                        table.Cell(10, 3).Range.Font.Bold = 0; // Ячейка 10,3
                        table.Cell(10, 3).Range.Font.Underline = 0; // Ячейка 10,3
                        table.Cell(10, 3).Range.Text = ""; // Ячейка 10,3
                        table.Cell(10, 5).Range.Font.Bold = 0; // Ячейка 10,5
                        table.Cell(10, 5).Range.Font.Underline = 0; // Ячейка 10,5
                        table.Cell(10, 5).Range.Text = ""; // Ячейка 10,5

                        // Получаем значения из комбобоксов
                        string value1 = comboBox1.SelectedItem?.ToString();
                        string value2 = comboBox2.SelectedItem?.ToString();
                        string value3 = comboBox4.SelectedItem?.ToString();
                        string value4 = comboBox3.SelectedItem?.ToString();


                        // Заполняем ячейки
                        table.Cell(5, 2).Range.Text = value1 ?? ""; // Ячейка 5,2
                        table.Cell(6, 2).Range.Text = value2 ?? ""; // Ячейка 6,2
                        table.Cell(2, 1).Range.Text = value4 ?? ""; // Ячейка 5,2
                        if (!string.IsNullOrEmpty(value3) && value3.Length >= 4)
                        {
                            table.Cell(7, 2).Range.Text = value3; // Ячейка 7,2
                            table.Cell(7, 4).Range.Text = value3.Substring(3, 1); // Ячейка 7,4
                        }
                        else
                        {
                            table.Cell(7, 2).Range.Text = ""; // Ячейка 7,2
                            table.Cell(7, 4).Range.Text = ""; // Ячейка 7,4
                        }

                        string textBoxValue = textBox1.Text ?? "";
                        if (textBoxValue.Length > 42)
                        {
                            table.Cell(8, 2).Range.Text = textBoxValue.Substring(0, 42); // Ячейка 8,2
                            table.Cell(9, 1).Range.Text = textBoxValue.Substring(42); // Ячейка 9,1
                        }
                        else
                        {
                            table.Cell(8, 2).Range.Text = textBoxValue; // Ячейка 8,2
                        }

                        table.Cell(10, 3).Range.Text = dateTimePicker1.Value.ToString("dd.MM.yyyy"); // Ячейка 10,3
                        table.Cell(10, 5).Range.Text = dateTimePicker2.Value.ToString("dd.MM.yyyy");

                        // Сохраняем изменения
                        wordDoc.Save();
                        MessageBox.Show("Таблица успешно обновлена.");
                    }
                    else
                    {
                        MessageBox.Show("В документе нет таблиц.");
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












        private void Form4_Load(object sender, EventArgs e)
        {
            Microsoft.Office.Interop.Word.Application wordApp = new Microsoft.Office.Interop.Word.Application();
            string relativePathFIO = @"БД\ФИО.docx";
            string relativePathSpecialty = @"БД\специальность.docx"; // Файл для специальностей
            string relativePathPM = @"БД\ПМ.docx"; // Файл для ПМ
            string relativePathGroup = @"БД\группа.docx"; // Файл для групп

            // Полные пути к файлам
            string fullPathFIO = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, relativePathFIO);
            string fullPathSpecialty = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, relativePathSpecialty);
            string fullPathPM = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, relativePathPM);
            string fullPathGroup = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, relativePathGroup);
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

        private void comboBox5_SelectedIndexChanged(object sender, EventArgs e)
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

        private void comboBox4_SelectedIndexChanged(object sender, EventArgs e)
        {

        }
    }
}
