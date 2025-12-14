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
    public partial class Form3 : Form
    {
        public Form3()
        {
            InitializeComponent();
        }

        SqlConnection con1 = new SqlConnection(@"Data Source=(LocalDB)\MSSQLLocalDB;AttachDbFilename=" + @AppDomain.CurrentDomain.BaseDirectory + @"Vet.mdf;Integrated Security=True");

        OleDbConnection connection = new OleDbConnection(ConfigurationManager.ConnectionStrings["vetDB"].ConnectionString);

        public int selectRecord = 1;
        public string SotrName;

        //Обновление данных
        public void LoadData()
        {
            connection.Open();
            dataGridView1.DataSource = null;
            OleDbCommand command = new OleDbCommand("select [id], [Владелец], [Телефон], [Кличка], [Вид], [Порода], [Возраст] from [Пациенты] order by id", connection);
            OleDbDataAdapter SDA = new OleDbDataAdapter(command);
            DataTable dt = new DataTable();
            SDA.Fill(dt);
            connection.Close();

            dataGridView1.DataSource = dt;
            dataGridView1.Columns[0].Width = 40;

            tabControl1.SelectedTab = tabPage1;

            //for (int i = 0; i < dataGridView1.Rows.Count; i++)
            //{

            //    OleDbCommand command1 = new OleDbCommand("select [Исход болезни] from [Амбулаторный журнал] where [Вид, пол, возраст и кличка] like N'%" + dataGridView1.Rows[i].Cells[3].Value.ToString() + "%'", connection);
            //    string ishod = "1";
            //    try
            //    {
            //        ishod = command1.ExecuteScalar().ToString();
            //    }
            //    catch
            //    {

            //    }
            //    if (ishod == "Смерть")
            //    {
            //        OleDbCommand com = new OleDbCommand("delete from [Пациенты] where [id]='" + dataGridView1.Rows[i].Cells[0].Value.ToString() + "'", connection);
            //        com.ExecuteNonQuery();
            //        dataGridView1.Rows.RemoveAt(i);
            //        i = 0;

            //    }
            //}

        }
        


        private void Form3_Load(object sender, EventArgs e)
        {
            LoadData();
        }

        private void button1_Click(object sender, EventArgs e)
        {
            if (radioButton2.Checked==true)
            {
                if (dataGridView1.Rows.Count >0)
                {
                    int currentRow = dataGridView1.CurrentCell.RowIndex;
                    selectRecord = Convert.ToInt32(dataGridView1.Rows[currentRow].Cells[0].Value.ToString());
                    Form4 f4 = new Form4();
                    f4.Show();
                    f4.LoadInfo(selectRecord);
                    this.Close();
                }
               
            }
            else
            {
                if (dataGridView3.Rows.Count > 0)
                {
                    int currentRow = dataGridView3.CurrentCell.RowIndex;
                    selectRecord = Convert.ToInt32(dataGridView3.Rows[currentRow].Cells[0].Value.ToString());
                    Form4 f4 = new Form4();
                    f4.Show();
                    f4.LoadInfo(selectRecord);
                    this.Close();
                }
            }
            
        }

        private void button4_Click(object sender, EventArgs e)
        {
            Form2 f2 = new Form2();
            
            f2.Show();
            f2.textBox1.Text = Convert.ToString(f2.NextNumber("Пациенты"));
            this.Close();
        }

        private void button2_Click(object sender, EventArgs e)
        {
            if (radioButton2.Checked == true)
            {
                if (dataGridView1.Rows.Count>0)
                {
                    int currentRow = dataGridView1.CurrentCell.RowIndex;
                    int id = Convert.ToInt32(dataGridView1.Rows[currentRow].Cells[0].Value.ToString());
                    Form2 f2 = new Form2();
                    f2.Show();
                    f2.button3.Visible = true;
                    f2.textBox1.Text = id.ToString();
                    f2.Activate();
                    f2.LoadInfoPac(id);
                }
                
            }
            else
            {
                if (dataGridView3.Rows.Count > 0)
                {
                    int currentRow = dataGridView3.CurrentCell.RowIndex;
                    int id = Convert.ToInt32(dataGridView3.Rows[currentRow].Cells[0].Value.ToString());
                    Form2 f2 = new Form2();
                    f2.Show();
                    f2.button3.Visible = true;
                    f2.textBox1.Text = id.ToString();
                    f2.Activate();
                    f2.LoadInfoPac(id);
                }
            }
            
        }

        private void Form3_Activated(object sender, EventArgs e)
        {
            LoadData();
        }

        //Удаление записи
        private void button3_Click(object sender, EventArgs e)
        {
            if (radioButton2.Checked==true)
            {
                DialogResult result = MessageBox.Show(
               "Вы действительно хотите удалить эту запись?",
               "Сообщение",
               MessageBoxButtons.YesNo,
               MessageBoxIcon.Information,
               MessageBoxDefaultButton.Button1,
               MessageBoxOptions.DefaultDesktopOnly);

                //Проверка удаления
                if (result == DialogResult.Yes)
                {
                    int currentRow = dataGridView1.CurrentCell.RowIndex;
                    int id = Convert.ToInt32(dataGridView1.Rows[currentRow].Cells[0].Value);

                    connection.Open();
                    OleDbCommand command = new OleDbCommand("delete from [Пациенты] where id=" + id.ToString() + "", connection);
                    command.ExecuteNonQuery();
                    connection.Close();

                    LoadData();

                }
                Form3 f3 = new Form3();
                f3.Focus();
            }
            else
            {
                DialogResult result = MessageBox.Show(
               "Вы действительно хотите удалить эту запись?",
               "Сообщение",
               MessageBoxButtons.YesNo,
               MessageBoxIcon.Information,
               MessageBoxDefaultButton.Button1,
               MessageBoxOptions.DefaultDesktopOnly);

                //Проверка удаления
                if (result == DialogResult.Yes)
                {
                    int currentRow = dataGridView3.CurrentCell.RowIndex;
                    int id = Convert.ToInt32(dataGridView3.Rows[currentRow].Cells[0].Value);

                    connection.Open();
                    OleDbCommand command = new OleDbCommand("delete from [Пациенты] where id=" + id.ToString() + "", connection);
                    command.ExecuteNonQuery();
                    connection.Close();

                    LoadData();

                }
                Form3 f3 = new Form3();
                f3.Focus();
            }
           

        }

        private void dataGridView1_CellContentDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            int currentRow = dataGridView1.CurrentCell.RowIndex;
            string name = dataGridView1.Rows[currentRow].Cells[3].Value.ToString();

            Karta f1 = new Karta();
            f1.Show();
            f1.LoadData(name);
            f1.GetInfo(name);

        }

        private void textBox1_TextChanged(object sender, EventArgs e)
        {
            if (radioButton2.Checked==true)
            {
                if (textBox1.Text.Length > 0)
                {
                    connection.Open();
                    OleDbCommand command = new OleDbCommand("select [id], [Владелец], [Телефон], [Кличка], [Вид], [Порода], [Возраст] from " +
                        "[Пациенты] where ([id] LIKE '%" + textBox1.Text + "%') " +
                         "or ([Владелец] like N'%" + textBox1.Text + "%') or ([Телефон] like '%" + textBox1.Text + "%') or ([E-mail] like '%" + textBox1.Text + "%') " +
                         "or ([Кличка] like N'%" + textBox1.Text + "%') or ([Вид] like N'%" + textBox1.Text + "%') or ([Порода] like N'%" + textBox1.Text + "%')", connection);
                    OleDbDataAdapter SDA = new OleDbDataAdapter(command);
                    DataTable dt = new DataTable();
                    SDA.Fill(dt);
                    connection.Close();
                    dataGridView1.DataSource = dt;
                }
                else
                {
                    LoadData();
                }
            }
            else
            {
                if (textBox1.Text.Length > 0)
                {
                    connection.Open();
                    OleDbCommand command = new OleDbCommand("select [id], [Кличка], [Вид], [Порода], [Возраст] from " +
                        "[Пациенты] where ([id] LIKE '%" + textBox1.Text + "%') " +
                         "or ([Владелец] like N'%" + textBox1.Text + "%') or ([Телефон] like '%" + textBox1.Text + "%') or ([E-mail] like '%" + textBox1.Text + "%') " +
                         "or ([Кличка] like N'%" + textBox1.Text + "%') or ([Вид] like N'%" + textBox1.Text + "%') or ([Порода] like N'%" + textBox1.Text + "%')", connection);
                    OleDbDataAdapter SDA = new OleDbDataAdapter(command);
                    DataTable dt = new DataTable();
                    SDA.Fill(dt);
                    connection.Close();
                    dataGridView3.DataSource = dt;
                }
                else
                {
                    connection.Open();
                    OleDbCommand command = new OleDbCommand("select [id], [Кличка], [Вид], [Порода], [Возраст] from [Пациенты] order by id", connection);
                    OleDbDataAdapter SDA = new OleDbDataAdapter(command);
                    DataTable dt = new DataTable();
                    SDA.Fill(dt);
                    connection.Close();

                    dataGridView3.DataSource = dt;
                    if (dataGridView3.Columns.Count > 0)
                        dataGridView3.Columns[0].Width = 40;
                }
            }
            
        }

        private void dataGridView1_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            int currentRow = dataGridView1.CurrentCell.RowIndex;
            string name = dataGridView1.Rows[currentRow].Cells[0].Value.ToString();

            Karta f1 = new Karta();
            f1.Show();
            f1.LoadData(dataGridView1.Rows[currentRow].Cells[3].Value.ToString());
            f1.GetInfo(name);
            f1.Text = "Карточка пациента " + dataGridView1.Rows[currentRow].Cells[3].Value.ToString(); 
            f1.SotrName = SotrName;


        }

        private void button5_Click(object sender, EventArgs e)
        {
            try
            {
                if (radioButton2.Checked==true)
                {
                    if (dataGridView1.Rows.Count >0)
                    {
                        int currentRow = dataGridView1.CurrentCell.RowIndex;
                        string name = dataGridView1.Rows[currentRow].Cells[0].Value.ToString();

                        Karta f1 = new Karta();
                        f1.Show();
                        f1.LoadData(dataGridView1.Rows[currentRow].Cells[1].Value.ToString());
                        f1.GetInfo(name);
                        f1.Text = "Карточка пациента " + dataGridView1.Rows[currentRow].Cells[1].Value.ToString();
                        f1.SotrName = SotrName;
                    }
                    
                }
                else
                {
                    if (dataGridView3.Rows.Count>0)
                    {
                        int currentRow = dataGridView3.CurrentCell.RowIndex;
                        string name = dataGridView3.Rows[currentRow].Cells[0].Value.ToString();

                        Karta f1 = new Karta();
                        f1.Show();
                        f1.LoadData(dataGridView3.Rows[currentRow].Cells[1].Value.ToString());
                        f1.GetInfo(name);
                        f1.Text = "Карточка пациента " + dataGridView3.Rows[currentRow].Cells[1].Value.ToString();
                        f1.SotrName = SotrName;
                    }
                    

                }
                
            }
            catch { }
           
        }

        private void наГлавнуюToolStripMenuItem_Click(object sender, EventArgs e)
        {
            this.Close();
            Form1 f1 = new Form1();
            f1.Focus();
        }

        private void сменитьПользоватьсяToolStripMenuItem_Click(object sender, EventArgs e)
        {
            this.Close();


            Vhod f2 = new Vhod();
            f2.ShowDialog();

            Form1 f1 = new Form1();
            f1.Hide();
        }

        private void выходИзПриложенияToolStripMenuItem_Click(object sender, EventArgs e)
        {
            Application.Exit();
        }

        

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }

        private void radioButton2_CheckedChanged(object sender, EventArgs e)
        {
            LoadData();
            
        }

        private void radioButton1_CheckedChanged(object sender, EventArgs e)
        {
            tabControl1.SelectedTab = tabPage2;
            {
                connection.Open();
                dataGridView2.DataSource = null;
                OleDbCommand command = new OleDbCommand("SELECT Пациенты.Id, Пациенты.Владелец\r\nFROM Пациенты\r\nINNER JOIN " +
                    "(\r\n    SELECT Владелец, MIN(Id) AS MinId\r\n    FROM Пациенты\r\n    GROUP BY Владелец\r\n) AS UniqueOwners\r\n " +
                    "ON Пациенты.Владелец = UniqueOwners.Владелец \r\n   AND Пациенты.Id = UniqueOwners.MinId\r\nORDER BY Пациенты.Владелец", connection);
                OleDbDataAdapter SDA = new OleDbDataAdapter(command);
                DataTable dt = new DataTable();
                SDA.Fill(dt);
                connection.Close();

                dataGridView2.DataSource = dt;
                if (dataGridView2.Columns.Count > 0 )
                    dataGridView2.Columns[0].Width = 40;
            }
            
            {
                
                    connection.Open();
                    OleDbCommand command = new OleDbCommand("select [id], [Кличка], [Вид], [Порода], [Возраст] from [Пациенты] order by id", connection);
                    OleDbDataAdapter SDA = new OleDbDataAdapter(command);
                    DataTable dt = new DataTable();
                    SDA.Fill(dt);
                    connection.Close();

                    dataGridView3.DataSource = dt;
                    if (dataGridView3.Columns.Count > 0)
                        dataGridView3.Columns[0].Width = 40;
                
            }            
            
         
        }

        private void dataGridView2_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            if (dataGridView2.Rows.Count > 0)
            {
                connection.Open();
                OleDbCommand command = new OleDbCommand("select [id], [Кличка], [Вид], [Порода], [Возраст] from [Пациенты] " +
                    $" WHERE [Владелец]='{dataGridView2.Rows[dataGridView2.CurrentCell.RowIndex].Cells[1].Value.ToString()}'", connection);
                OleDbDataAdapter SDA = new OleDbDataAdapter(command);
                DataTable dt = new DataTable();
                SDA.Fill(dt);
                connection.Close();

                dataGridView3.DataSource = dt;
                if (dataGridView3.Columns.Count > 0)
                    dataGridView3.Columns[0].Width = 40;
            }
        }
    }
}
