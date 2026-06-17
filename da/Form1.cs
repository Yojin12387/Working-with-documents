using Microsoft.Office.Interop.Word;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using Word = Microsoft.Office.Interop.Word;

namespace da
{
    public partial class Form1 : Form
    {
        public Form1()
        {
            InitializeComponent();
        }

      
    

        private void Form1_Load(object sender, EventArgs e)
        {

        }

        private void button1_Click(object sender, EventArgs e)
        {

        }

        private void button1_Click_1(object sender, EventArgs e)
        {
            Form6 form6 = new Form6(); // Создаем экземпляр формы 3
            form6.Show(); // Показываем форму 3
            this.Hide(); // Скрываем текущую форму
        }

        private void button2_Click(object sender, EventArgs e)
        {
            System.Windows.Forms.Application.Exit(); // Явно указываем пространство имен
        }


    }
}
