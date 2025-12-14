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
using System.Data.OleDb;
using System.Configuration;

namespace Ветстанция
{
    public partial class Form4 : Form
    {
        public Form4()
        {
            InitializeComponent();
        }

        SqlConnection con1 = new SqlConnection(@"Data Source=(LocalDB)\MSSQLLocalDB;AttachDbFilename=" + @AppDomain.CurrentDomain.BaseDirectory + @"Vet.mdf;Integrated Security=True");

        OleDbConnection connection = new OleDbConnection(ConfigurationManager.ConnectionStrings["vetDB"].ConnectionString);


        public string SotrName = "";

        //Следующий id записи
        public int NextNumber(string tableName)
        {
            int result = 1;
            connection.Open();
            OleDbCommand command = new OleDbCommand("Select [Id] from [" + tableName + "] order by Id DESC", connection);
            OleDbDataAdapter SDA = new OleDbDataAdapter(command);
            DataTable dt = new DataTable();
            SDA.Fill(dt);
            connection.Close();
            if (dt.Rows.Count>0)
            {
                result = (Convert.ToInt32(dt.Rows[0][0].ToString()) + 1);
            }
            
            return result;
        }
        //Загрузка данных при переходе с формы Пациенты
        public void LoadInfo(int id)
        {
            connection.Open();
            //Заполнение имеющихся данных о владельце
            OleDbCommand command1 = new OleDbCommand("select [Владелец] from [Пациенты] where [id]=" + id.ToString()+"", connection);
            comboBox5.Text = command1.ExecuteScalar().ToString();

            OleDbCommand command2 = new OleDbCommand("select [E-mail] from [Пациенты] where [id]=" + id.ToString() + "", connection);
            try
            {
                textBox2.Text = command2.ExecuteScalar().ToString();
            }
            catch
            {

            }

            OleDbCommand command3 = new OleDbCommand("select [Телефон] from [Пациенты] where [id]=" + id.ToString() + "", connection);
            maskedTextBox1.Text = command3.ExecuteScalar().ToString();

            //Заполнение данных о животном
            OleDbCommand command4 = new OleDbCommand("select [Вид] from [Пациенты] where [id]=" + id.ToString() + "", connection);
            comboBox2.Text = command4.ExecuteScalar().ToString();

            OleDbCommand command5 = new OleDbCommand("select [Порода] from [Пациенты] where [id]=" + id.ToString() + "", connection);
            try
            {
                comboBox3.Text = command5.ExecuteScalar().ToString();
            }
            catch
            {

            }

            OleDbCommand command6 = new OleDbCommand("select [Кличка] from [Пациенты] where [id]=" + id.ToString() + "", connection);
            textBox5.Text = command6.ExecuteScalar().ToString();

            OleDbCommand command7 = new OleDbCommand("select [Возраст] from [Пациенты] where [id]=" + id.ToString() + "", connection);
            textBox6.Text = command7.ExecuteScalar().ToString();

            connection.Close();
        }

        
        //Закрытие формы кнопкой Отмена
        private void button2_Click(object sender, EventArgs e)
        {
            this.Close();
        }

        //Проверка заполнения ключевых полей
        private void groupBox2_Enter(object sender, EventArgs e)
        {
            if ((comboBox1.Text.Length > 0) & (maskedTextBox1.Text.Length > 3) & (textBox5.TextLength > 0) 
                & (comboBox2.Text.Length > 0) & (textBox6.TextLength > 0) 
                & (comboBox4.Text.Length > 0) & (comboBox5.Text.Length > 0))
            {
                button1.Enabled = true;
            }
            else
            {
                button1.Enabled = false;
            }
        }

        //Проверка заполнения ключевых полей
        private void groupBox2_Leave(object sender, EventArgs e)
        {
            if ((comboBox1.Text.Length > 0) & (maskedTextBox1.Text.Length > 3) & (textBox5.TextLength > 0) & (comboBox2.Text.Length > 0) & (textBox6.TextLength > 0) &  (comboBox4.Text.Length > 0) & (comboBox5.Text.Length > 0))
            {
                button1.Enabled = true;
            }
            else
            {
                button1.Enabled = false;
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            //Проверка есть ли данные о животном в таблице Пациенты
            connection.Open();
            OleDbCommand command = new OleDbCommand("select * from [Пациенты] where [Владелец]=@hos and [Кличка]=@name", connection);
            command.Parameters.AddWithValue("hos", comboBox5.Text);
            command.Parameters.AddWithValue("name", textBox5.Text);
            //Если данных нет - предложение внести
            if (command.ExecuteScalar()==null)
            {
                DialogResult result = MessageBox.Show(
                "Хотите добавить данные в таблицу «Пациенты»?",
                "Сообщение",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Information,
                MessageBoxDefaultButton.Button1,
                MessageBoxOptions.DefaultDesktopOnly);

                if (result == DialogResult.Yes)
                {
                    this.Activate();
                    //Добавление данных о животном в таблицу Пациенты
                    OleDbCommand addInfo = new OleDbCommand("insert into [Пациенты] (Id,Владелец, Телефон, [E-mail], Кличка, Вид, Порода, Возраст, " +
                        "[Прививка бешенство], [Прививка бруцеллёз], [Прививка столбняк], [Прививка лейкоз], [Прививка туберкулез])" +
                        "VALUES (@id,@hos, @tel, @mail, @name, @vid, @poroda, @age, '-', '-', '-', '-', '-')", connection);
                    addInfo.Parameters.AddWithValue("id", textBox8.Text);
                    addInfo.Parameters.AddWithValue("hos", comboBox5.Text);
                    addInfo.Parameters.AddWithValue("tel", maskedTextBox1.Text);
                    addInfo.Parameters.AddWithValue("mail", textBox2.Text);
                    addInfo.Parameters.AddWithValue("name", textBox5.Text);
                    addInfo.Parameters.AddWithValue("vid", comboBox2.Text);
                    addInfo.Parameters.AddWithValue("poroda", comboBox3.Text);
                    addInfo.Parameters.AddWithValue("age", textBox6.Text);
                    try
                    {
                        addInfo.ExecuteNonQuery();
                        MessageBox.Show("Данные успешно добавлены!");
                    }
                    catch
                    {
                        MessageBox.Show("Ошибка! Данные не добавлены!");
                    }
                }
            }
            else
            {

            }
            


            //Добавление записи в амбулаторный журнал
            OleDbCommand addNewRecord = new OleDbCommand("insert into [Амбулаторный журнал] (id, [Дата поступления], " +
                "[Хозяйство или владелец], [Вид, пол, возраст и кличка], [Диагноз первоначальный], [Дополнительные исследования, заметки], [Специалист]) " +
                "VALUES (@id, @date, @hos, @info, @diagnoz, @dop, @sotr)", connection);
            addNewRecord.Parameters.AddWithValue("id", textBox9.Text);
            addNewRecord.Parameters.AddWithValue("date", dateTimePicker1.Value.ToShortDateString());
            addNewRecord.Parameters.AddWithValue("hos", comboBox5.Text);
            addNewRecord.Parameters.AddWithValue("info", (comboBox2.Text +", "+comboBox1.Text + ", " + textBox6.Text + ", " + textBox5.Text));
            addNewRecord.Parameters.AddWithValue("diagnoz", comboBox4.Text);
            addNewRecord.Parameters.AddWithValue("dop", textBox7.Text);
            addNewRecord.Parameters.AddWithValue("sotr", SotrName);
            try
            {
                addNewRecord.ExecuteNonQuery();
                MessageBox.Show("Данные успешно добавлены!");
                this.Close();
                Form1 f1 = new Form1();
                f1.Activate();
            }
            catch
            {
                MessageBox.Show("Ошибка! Данные не добавлены!");
            }
            connection.Close();



        }

        
        private void Form4_Load(object sender, EventArgs e)
        {
            dateTimePicker1.Value = DateTime.Now;
            textBox8.Text = NextNumber("Пациенты").ToString();
            textBox9.Text = NextNumber("Амбулаторный журнал").ToString();

            {
                //Загрузка видов животных
                connection.Open();
                OleDbCommand command = new OleDbCommand("Select [Название] from [Виды животных]", connection);
                OleDbDataAdapter SDA = new OleDbDataAdapter(command);
                DataTable dt = new DataTable();
                SDA.Fill(dt);
                connection.Close();

                comboBox2.Items.Clear();
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    comboBox2.Items.Add(dt.Rows[i][0].ToString());
                }
                if (comboBox2.Items.Count > 0)
                {
                    comboBox2.SelectedIndex = 0;
                }
            }
            

            {
                //Загрузка клиентов
                connection.Open();
                OleDbCommand command = new OleDbCommand("SELECT DISTINCT Владелец FROM Пациенты ORDER BY Владелец", connection);
                OleDbDataAdapter SDA = new OleDbDataAdapter(command);
                DataTable dt = new DataTable();
                SDA.Fill(dt);
                connection.Close();

                comboBox5.Items.Clear();
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    comboBox5.Items.Add(dt.Rows[i][0].ToString());
                }
                if (comboBox5.Items.Count > 0)
                {
                    comboBox5.SelectedIndex = 0;
                }
            }
        }

        private void button3_Click(object sender, EventArgs e)
        {
            if ((comboBox1.Text.Length > 0) & (maskedTextBox1.Text.Length > 3) & (textBox5.TextLength > 0) & (comboBox2.Text.Length > 0) & (textBox6.TextLength > 0) &  (comboBox4.Text.Length > 0) & (comboBox1.Text.Length > 0))
            {
                button1.Enabled = true;
            }
            else
            {
                button1.Enabled = false;
            }
        }

        private void textBox6_KeyPress(object sender, KeyPressEventArgs e)
        {
            char ch = e.KeyChar;

            if (!Char.IsDigit(ch) && ch != 8) //Если символ, введенный с клавы - не цифра (IsDigit),
            {
                e.Handled = true;// то событие не обрабатывается. ch!=8 (8 - это Backspace)
            }
        }

        private void comboBox2_SelectedIndexChanged(object sender, EventArgs e)
        {
            //Загрузка пород животных
            connection.Close();
            connection.Open();
            OleDbCommand command = new OleDbCommand("Select [Название] from [Породы животных] " +
                $"WHERE [Вид]='{comboBox2.Text}'", connection);
            OleDbDataAdapter SDA = new OleDbDataAdapter(command);
            DataTable dt = new DataTable();
            SDA.Fill(dt);
            connection.Close();

            comboBox3.Items.Clear();
            for (int i = 0; i < dt.Rows.Count; i++)
            {
                comboBox3.Items.Add(dt.Rows[i][0].ToString());
            }
            if (comboBox3.Items.Count > 0)
            {
                comboBox3.SelectedIndex = 0;
            }
            else
                { comboBox3.Text=""; }

        }

        private void button5_Click(object sender, EventArgs e)
        {
            SpravTypeAnimals typeAnimals = new SpravTypeAnimals();
            typeAnimals.ShowDialog();
        }

        private void button4_Click(object sender, EventArgs e)
        {
            SpravAnimalBreeds animalBreeds = new SpravAnimalBreeds();
            animalBreeds.ShowDialog();
        }

        private void button6_Click(object sender, EventArgs e)
        {
            Diagnoses diagnoses = new Diagnoses();
            diagnoses.ShowDialog();
        }

        private void comboBox5_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (comboBox5.Text.Length > 0)
            {
                //Загрузка телефона владельца
                connection.Open();
                OleDbCommand command = new OleDbCommand("Select [Телефон], [E-mail] from [Пациенты] " +
                    $"WHERE [Владелец]='{comboBox5.Text}'", connection);
                OleDbDataAdapter SDA = new OleDbDataAdapter(command);
                DataTable dt = new DataTable();
                SDA.Fill(dt);
                connection.Close();

                maskedTextBox1.Text = dt.Rows[0][0].ToString();
                textBox2.Text = dt.Rows[0][1].ToString();
            }
            
        }
    }
}
