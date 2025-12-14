using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace Ветстанция
{
    public partial class Form1 : Form
    {
        public Form1()
        {
            InitializeComponent();
        }

        public string SotrName = "";

        private void pictureBox1_Click(object sender, EventArgs e)
        {

        }

        private void button2_Click(object sender, EventArgs e)
        {
            Form3 f3 = new Form3();
            f3.Show();
            f3.SotrName = SotrName;
        }

        private void button1_Click(object sender, EventArgs e)
        {
            Form4 f2 = new Form4();
            f2.Show();
            f2.SotrName = SotrName;
        }

        private void button3_Click(object sender, EventArgs e)
        {
            Journal_A f1 = new Journal_A();
            f1.Show();
            f1.SotrName = SotrName;
        }

        private void button4_Click(object sender, EventArgs e)
        {
            Journal_Pr f1 = new Journal_Pr();
            f1.Show();
        }

        private void Form1_FormClosed(object sender, FormClosedEventArgs e)
        {
            Application.Exit();
        }

        private void Form1_Activated(object sender, EventArgs e)
        {

        }

        private void button5_Click(object sender, EventArgs e)
        {
            Sklad sklad = new Sklad();
            sklad.Show();
            this.Hide();
        }
    }
}
