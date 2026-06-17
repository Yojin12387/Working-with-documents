using System;
using System.Drawing;
using System.Windows.Forms;

namespace da
{
    public partial class Form5 : Form
    {
        public string FileName { get; private set; } // Свойство для хранения имени файла

        public Form5()
        {
            InitializeComponent();
            this.Text = "Введите имя файла"; // Устанавливаем заголовок формы
            InitializeControls(); // Инициализируем элементы управления
        }

        private void InitializeControls()
        {
            // Создаем и настраиваем элементы управления
            Label label = new Label() { Text = "Имя файла:", AutoSize = true, Location = new Point(10, 10) };
            TextBox txtFileName = new TextBox() { Location = new Point(10, 30), Width = 200 };
            Button btnOk = new Button() { Text = "OK", Location = new Point(10, 60) };
            Button btnCancel = new Button() { Text = "Отмена", Location = new Point(120, 60) };

            // Обработчик для кнопки OK
            btnOk.Click += (sender, e) =>
            {
                FileName = txtFileName.Text; // Сохраняем введенное имя
                if (string.IsNullOrWhiteSpace(FileName)) // Проверка на пустое имя
                {
                    MessageBox.Show("Имя файла не может быть пустым.", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }
                this.DialogResult = DialogResult.OK; // Устанавливаем результат диалога
                this.Close(); // Закрываем форму
            };

            // Обработчик для кнопки Отмена
            btnCancel.Click += (sender, e) =>
            {
                this.DialogResult = DialogResult.Cancel; // Устанавливаем результат диалога
                this.Close(); // Закрываем форму
            };

            // Добавляем элементы управления на форму
            this.Controls.Add(label);
            this.Controls.Add(txtFileName);
            this.Controls.Add(btnOk);
            this.Controls.Add(btnCancel);
            this.ClientSize = new Size(250, 100); // Устанавливаем размер формы
        }

        private void Form5_Load(object sender, EventArgs e)
        {
            // Здесь можно добавить дополнительную логику при загрузке формы, если необходимо
        }
    }
}
