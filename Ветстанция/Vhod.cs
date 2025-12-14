using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Data.SqlClient;

namespace Ветстанция
{
    public partial class Vhod : Form
    {
        public Vhod()
        {
            InitializeComponent();
            textBox2.UseSystemPasswordChar = true;
        }

        SqlConnection con = new SqlConnection(@"Data Source=(LocalDB)\MSSQLLocalDB;AttachDbFilename=" + @AppDomain.CurrentDomain.BaseDirectory + @"Vet.mdf;Integrated Security=True");

        private void checkBox1_CheckedChanged(object sender, EventArgs e)
        {
            if (checkBox1.Checked)
            {
                textBox2.UseSystemPasswordChar = false;
            }
            else
            {
                textBox2.UseSystemPasswordChar = true;
            }
        }

        private void button2_Click(object sender, EventArgs e)
        {
            Application.Exit();
        }

        private void button1_Click(object sender, EventArgs e)
        {
            if ((textBox1.Text.Length>0) & (textBox2.Text.Length>0))
            {
                string waitPassword = "";
                con.Open();
                SqlCommand command = new SqlCommand("select [Пароль] from [Сотрудники] where [Логин]='" + textBox1.Text + "'",con);
                try
                {
                     waitPassword = command.ExecuteScalar().ToString().ToLower();
                }
                catch
                {
                    MessageBox.Show("Пользователь не найден!");
                }
                string inputPassword = textBox2.Text.ToLower();

                if (inputPassword==waitPassword)
                {
                    Form1 f1 = new Form1();
                    SqlCommand com1 = new SqlCommand("select [ФИО] from [Сотрудники] where [Логин]=N'" + textBox1.Text + "'", con);
                    f1.SotrName = com1.ExecuteScalar().ToString();

                    f1.Show();
                    this.Visible = false;
                    textBox1.Text = "";
                    textBox2.Text = "";
                    
                    
                }
                else
                {
                    MessageBox.Show("Неправильный логин или пароль!");
                }
                con.Close();
            }
            else
            {
                MessageBox.Show("Заполните поля логин и пароль!");
            }
        }

        private void Vhod_FormClosed(object sender, FormClosedEventArgs e)
        {
            Application.Exit();
        }
    }
}
