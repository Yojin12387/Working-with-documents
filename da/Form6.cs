using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace da
{
    public partial class Form6 : Form
    {
        public Form6()
        {
            InitializeComponent();
        }

        private void Form6_Load(object sender, EventArgs e)
        {

        }

        private void button1_Click(object sender, EventArgs e)
        {
            // Создаем экземпляр второй формы
            Form2 secondForm = new Form2();

            // Скрываем текущую форму (если нужно)
            this.Hide();

            // Показываем вторую форму
            secondForm.Show();
        }

        private void button2_Click(object sender, EventArgs e)
        {
            Form3 form3 = new Form3(); // Создаем экземпляр формы 3
            form3.Show(); // Показываем форму 3
            this.Hide(); // Скрываем текущую форму
        }

       

        private void button3_Click_1(object sender, EventArgs e)
        {
            Form4 form4 = new Form4(); // Создаем экземпляр формы 4
            form4.Show(); // Показываем форму 4
            this.Hide(); // Скрываем текущую форму
        }
    }
}
