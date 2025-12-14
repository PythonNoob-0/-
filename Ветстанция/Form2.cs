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
using System.Diagnostics;
using System.Configuration;
using System.Data.OleDb;

namespace Ветстанция
{
    public partial class Form2 : Form
    {
        public Form2()
        {
            InitializeComponent();
        }

        OleDbConnection con = new OleDbConnection(ConfigurationManager.ConnectionStrings["vetDB"].ConnectionString);


        //Следующий id записи
        public int NextNumber(string tableName)
        {
            int result = 1;
            con.Open();
            OleDbCommand command = new OleDbCommand("Select [Id] from [" + tableName + "] order by Id DESC", con);
            OleDbDataAdapter SDA = new OleDbDataAdapter(command);
            DataTable dt = new DataTable();
            SDA.Fill(dt);
            con.Close();
            if (dt.Rows.Count > 0)
            {
                result = (Convert.ToInt32(dt.Rows[0][0].ToString()) + 1);
            }

            return result;
        }

        public void LoadInfoPac(int id)
        {
            con.Open();
            //Заполнение имеющихся данных о владельце
            OleDbCommand command1 = new OleDbCommand("select [Владелец] from [Пациенты] where [id]=" + id.ToString() + "", con);
            textBox4.Text = command1.ExecuteScalar().ToString();

            OleDbCommand command2 = new OleDbCommand("select [E-mail] from [Пациенты] where [id]=" + id.ToString() + "", con);
            try
            {
                textBox6.Text = command2.ExecuteScalar().ToString();
            }
            catch
            {

            }

            OleDbCommand command3 = new OleDbCommand("select [Телефон] from [Пациенты] where [id]=" + id.ToString() + "", con);
            maskedTextBox1.Text = command3.ExecuteScalar().ToString();

            //Заполнение данных о животном
            OleDbCommand command4 = new OleDbCommand("select [Вид] from [Пациенты] where [id]=" + id.ToString() + "", con);
            comboBox1.Text = command4.ExecuteScalar().ToString();

            OleDbCommand command5 = new OleDbCommand("select [Порода] from [Пациенты] where [id]=" + id.ToString() + "", con);
            try
            {
                comboBox2.Text = command5.ExecuteScalar().ToString();
            }
            catch
            {

            }

            OleDbCommand command6 = new OleDbCommand("select [Кличка] from [Пациенты] where [id]=" + id.ToString() + "", con);
            textBox5.Text = command6.ExecuteScalar().ToString();

            OleDbCommand command7 = new OleDbCommand("select [Возраст] from [Пациенты] where [id]=" + id.ToString() + "", con);
            textBox3.Text = command7.ExecuteScalar().ToString();

            OleDbCommand com = new OleDbCommand("select [Прививка бешенство], [Прививка бруцеллёз], [Прививка столбняк], [Прививка лейкоз], [Прививка туберкулез] from [Пациенты] where [id]=" + id.ToString() + "", con);
            OleDbDataAdapter SDA = new OleDbDataAdapter(com);
            DataTable dt = new DataTable();
            SDA.Fill(dt);

            try
            {
                if (dt.Rows[0][0].ToString() == "-")
                {
                    checkBox1.Text = checkBox1.Text + " Нет данных!";
                }
                else
                {
                    dateTimePicker1.Value = Convert.ToDateTime(dt.Rows[0][0].ToString());
                    dateTimePicker1.Visible = true;
                }

                if (dt.Rows[0][1].ToString() == "-")
                {
                    checkBox2.Text = checkBox2.Text + " Нет данных!";
                }
                else
                {
                    dateTimePicker2.Value = Convert.ToDateTime(dt.Rows[0][1].ToString());
                    dateTimePicker2.Visible = true;
                }

                if (dt.Rows[0][2].ToString() == "-")
                {
                    checkBox3.Text = checkBox3.Text + " Нет данных!";
                }
                else
                {
                    dateTimePicker3.Value = Convert.ToDateTime(dt.Rows[0][2].ToString());
                    dateTimePicker3.Visible = true;
                }

                if (dt.Rows[0][3].ToString() == "-")
                {
                    checkBox4.Text = checkBox4.Text + " Нет данных!";
                }
                else
                {
                    dateTimePicker4.Value = Convert.ToDateTime(dt.Rows[0][3].ToString());
                    dateTimePicker4.Visible = true;
                }

                if (dt.Rows[0][4].ToString() == "-")
                {
                    checkBox5.Text = checkBox5.Text + " Нет данных!";
                }
                else
                {
                    dateTimePicker5.Value = Convert.ToDateTime(dt.Rows[0][4].ToString());
                    dateTimePicker5.Visible = true;
                }
            }
            catch
            {

            }
            con.Close();
        }

        private void label4_Click(object sender, EventArgs e)
        {

        }

        private void groupBox2_Leave(object sender, EventArgs e)
        {
            if ((comboBox2.Text.Length > 0) & (textBox3.Text.Length > 0) & (textBox4.Text.Length > 0) & (textBox6.Text.Length > 0) & (comboBox1.Text.Length>0) & (maskedTextBox1.Text.Length>5))
            {
                button1.Enabled= true;
            }
            else
            {
                button1.Enabled = false;
            }
        }

        private void button2_Click(object sender, EventArgs e)
        {
            this.Close();
        }

        private void checkBox1_CheckedChanged(object sender, EventArgs e)
        {
            if (checkBox1.Checked)
            {
                dateTimePicker1.Visible = true;
            }
            else
            {
                dateTimePicker1.Visible = false;
            }
        }

        private void checkBox2_CheckedChanged(object sender, EventArgs e)
        {
            if (checkBox2.Checked)
            {
                dateTimePicker2.Visible = true;
            }
            else
            {
                dateTimePicker2.Visible = false;
            }
        }

        private void checkBox3_CheckedChanged(object sender, EventArgs e)
        {
            if (checkBox3.Checked)
            {
                dateTimePicker3.Visible = true;
            }
            else
            {
                dateTimePicker3.Visible = false;
            }
        }

        private void checkBox4_CheckedChanged(object sender, EventArgs e)
        {
            if (checkBox4.Checked)
            {
                dateTimePicker4.Visible = true;
            }
            else
            {
                dateTimePicker4.Visible = false;
            }
        }

        private void checkBox5_CheckedChanged(object sender, EventArgs e)
        {
            if (checkBox5.Checked)
            {
                dateTimePicker5.Visible = true;
            }
            else
            {
                dateTimePicker5.Visible = false;
            }
        }

        private void Form2_Load(object sender, EventArgs e)
        {
            // textBox1.Text = Convert.ToString(NextNumber("Пациенты"));

            
            //Загрузка видов животных
            con.Open();
            OleDbCommand command = new OleDbCommand("Select [Название] from [Виды животных]", con);
            OleDbDataAdapter SDA = new OleDbDataAdapter(command);
            DataTable dt = new DataTable();
            SDA.Fill(dt);
            con.Close();

            comboBox2.Items.Clear();
            for (int i = 0; i < dt.Rows.Count; i++)
            {
                comboBox2.Items.Add(dt.Rows[i][0].ToString());
            }

        }

        private void button1_Click(object sender, EventArgs e)
        {
            con.Open();
            OleDbCommand command = new OleDbCommand("insert into [Пациенты] VALUES (@id, @hos, @tel, @mail, @name, @vid, @poroda, @age, @p1, @p2, @p3,@p4, @p5)", con);
            command.Parameters.AddWithValue("id", textBox1.Text);
            //Владелец
            command.Parameters.AddWithValue("hos", textBox4.Text);
            command.Parameters.AddWithValue("tel", maskedTextBox1.Text);
            command.Parameters.AddWithValue("mail", textBox6.Text);
            //Животное
            command.Parameters.AddWithValue("name", textBox5.Text);
            command.Parameters.AddWithValue("vid", comboBox1.Text);
            command.Parameters.AddWithValue("poroda", comboBox2.Text);
            command.Parameters.AddWithValue("age", textBox3.Text);
            //Прививки
            if (checkBox1.Checked)
            {
                command.Parameters.AddWithValue("p1", dateTimePicker1.Text);
            }
            else
                command.Parameters.AddWithValue("p1", "-");

            if (checkBox2.Checked)
            {
                command.Parameters.AddWithValue("p2", dateTimePicker2.Text);
            }
            else
                command.Parameters.AddWithValue("p2", "-");

            if (checkBox3.Checked)
            {
                command.Parameters.AddWithValue("p3", dateTimePicker3.Text);
            }
            else
                command.Parameters.AddWithValue("p3", "-");

            if (checkBox4.Checked)
            {
                command.Parameters.AddWithValue("p4", dateTimePicker4.Text);
            }
            else
                command.Parameters.AddWithValue("p4", "-");

            if (checkBox5.Checked)
            {
                command.Parameters.AddWithValue("p5", dateTimePicker5.Text);
            }
            else
                command.Parameters.AddWithValue("p5", "-");

            //Добавление записи
            command.ExecuteNonQuery();
            MessageBox.Show("Данные успешно сохранены!");
            Form1 f1 = new Form1();
            f1.Activate();
            this.Close();

        }

        private void button3_Click(object sender, EventArgs e)
        {
            con.Open();
            OleDbCommand command = new OleDbCommand("update [Пациенты] set [Владелец]=@hos, [Телефон]=@tel, [E-mail]=@mail, [Вид]=@vid, [Порода]=@poroda," +
                "[Возраст]=@age, [Кличка]=@name, [Прививка бешенство]=@p1, [Прививка бруцеллёз]=@p2, [Прививка столбняк]=@p3, " +
                "[Прививка лейкоз]=@p4, [Прививка туберкулез]=@p5 where [id]=@id", con);
            //Владелец
            command.Parameters.AddWithValue("hos", textBox4.Text);
            command.Parameters.AddWithValue("tel", maskedTextBox1.Text);
            command.Parameters.AddWithValue("mail", textBox6.Text);
            //Животное
            command.Parameters.AddWithValue("vid", comboBox1.Text);
            command.Parameters.AddWithValue("poroda", comboBox2.Text);
            command.Parameters.AddWithValue("age", textBox3.Text);
            command.Parameters.AddWithValue("name", textBox5.Text);
            //Прививки
            command.Parameters.AddWithValue("p1", dateTimePicker1.Value.ToString());
            command.Parameters.AddWithValue("p2", dateTimePicker2.Value.ToString());
            command.Parameters.AddWithValue("p3", dateTimePicker3.Value.ToString());
            command.Parameters.AddWithValue("p4", dateTimePicker4.Value.ToString());
            command.Parameters.AddWithValue("p5", dateTimePicker5.Value.ToString());

            //Запись
            command.Parameters.AddWithValue("id", textBox1.Text);
            command.ExecuteNonQuery();
            MessageBox.Show("Данные успешно обновлены!");
            this.Close();
            Form3 f3 = new Form3();
            f3.Show();



        }

        private void textBox3_KeyPress(object sender, KeyPressEventArgs e)
        {
            char ch = e.KeyChar;

            if (!Char.IsDigit(ch) && ch != 8) //Если символ, введенный с клавы - не цифра (IsDigit),
            {
                e.Handled = true;// то событие не обрабатывается. ch!=8 (8 - это Backspace)
            }
        }

        private void button4_Click(object sender, EventArgs e)
        {
            if ((comboBox2.Text.Length > 0) & (textBox3.Text.Length > 0) & (textBox4.Text.Length > 0) & (textBox6.Text.Length > 0) & (comboBox1.Text.Length > 0) & (maskedTextBox1.Text.Length > 5))
            {
                button1.Enabled = true;
            }
            else
            {
                button1.Enabled = false;
            }
        }

        private void comboBox2_SelectedIndexChanged(object sender, EventArgs e)
        {
            //Загрузка пород животных в зависимости от выбора вида
            con.Open();
            OleDbCommand command = new OleDbCommand("Select [Название] from [Породы животных] " +
                $"WHERE [Вид]='%{comboBox2.Text.ToString()}%'", con);
            OleDbDataAdapter SDA = new OleDbDataAdapter(command);
            DataTable dt = new DataTable();
            SDA.Fill(dt);
            con.Close();

            comboBox3.Items.Clear();
            for (int i = 0; i < dt.Rows.Count; i++)
            {
                comboBox3.Items.Add(dt.Rows[i][0].ToString());
            }
        }

        private void button5_Click(object sender, EventArgs e)
        {
            SpravTypeAnimals typeAnimals = new SpravTypeAnimals();
            typeAnimals.ShowDialog();
        }

        private void comboBox1_SelectedIndexChanged(object sender, EventArgs e)
        {

        }
    }
}
