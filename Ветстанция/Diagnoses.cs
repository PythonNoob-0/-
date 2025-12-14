using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Configuration;
using System.Data;
using System.Data.OleDb;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace Ветстанция
{
    public partial class Diagnoses : Form
    {
        public Diagnoses()
        {
            InitializeComponent();
        }

        OleDbConnection connection = new OleDbConnection(ConfigurationManager.ConnectionStrings["vetDB"].ConnectionString);
        double update = 0;

        void LoadData()
        {
            connection.Open();
            OleDbCommand command = new OleDbCommand("Select * from [Диагнозы]", connection);
            OleDbDataAdapter SDA = new OleDbDataAdapter(command);
            DataTable dt = new DataTable();
            SDA.Fill(dt);
            connection.Close();

            dataGridView1.DataSource = dt;

            if (dt.Rows.Count > 0)
            {
                textBox1.Text = dataGridView1.Rows[0].Cells[0].Value.ToString();

                textBox2.Text = dataGridView1.Rows[0].Cells[1].Value.ToString();
                textBox3.Text = dataGridView1.Rows[0].Cells[2].Value.ToString();
                textBox4.Text = dataGridView1.Rows[0].Cells[3].Value.ToString();
            }
        }

        private void label1_Click(object sender, EventArgs e)
        {

        }

        private void Diagnoses_Load(object sender, EventArgs e)
        {
            LoadData();
        }

        private void dataGridView1_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            textBox1.Text = dataGridView1.Rows[dataGridView1.CurrentCell.RowIndex].Cells[0].Value.ToString();

            textBox2.Text = dataGridView1.Rows[dataGridView1.CurrentCell.RowIndex].Cells[1].Value.ToString();
            textBox3.Text = dataGridView1.Rows[dataGridView1.CurrentCell.RowIndex].Cells[2].Value.ToString();
            textBox4.Text = dataGridView1.Rows[dataGridView1.CurrentCell.RowIndex].Cells[3].Value.ToString();
        }

        private void button1_Click(object sender, EventArgs e)
        {
            if (button2.Text == "Изменить диагноз")
            {
                update = 0;
                button1.Enabled = false;

                textBox2.Enabled = true;
                textBox3.Enabled = true;
                textBox4.Enabled = true;

                textBox2.Text = "";
                textBox3.Text = "";
                textBox4.Text = "";

                button2.Text = "Сохранить";
                button3.Text = "Отменить";
            }
        }

        private void button2_Click(object sender, EventArgs e)
        {
            if (button2.Text == "Изменить диагноз")
            {
                update = 1;
                button1.Enabled = false;

                textBox2.Enabled = true;
                textBox3.Enabled = true;
                textBox4.Enabled = true;

                button2.Text = "Сохранить";
                button3.Text = "Отменить";
            }
            else
            {
                if (update == 0)
                //Добавление диагноза
                {
                    OleDbCommand addData = new OleDbCommand("INSERT INTO [Диагнозы] ([Название диагноза], [Код МКБ], [Описание]) " +
                        $"VALUES ('{textBox2.Text}', '{textBox3.Text}', '{textBox4.Text}')", connection);

                    try
                    {
                        connection.Open();
                        addData.ExecuteNonQuery();
                        connection.Close();

                        LoadData();
                        MessageBox.Show("Диагноз успешно добавлен");

                        button1.Enabled = true;

                        textBox2.Enabled = false;
                        textBox3.Enabled = false;
                        textBox4.Enabled = false;

                        button2.Text = "Изменить диагноз";
                        button3.Text = "Удалить диагноз";
                    }
                    catch (Exception ex) 
                    { MessageBox.Show(ex.Message); connection.Close(); } 
                    
                }
                //Изменение диагноза
                else
                {
                    OleDbCommand updateData = new OleDbCommand($"UPDATE [Диагнозы] SET [Название диагноза]='{textBox2.Text}', " +
                        $"[Код МКБ]='{textBox3.Text}', [Описание]='{textBox4.Text}' " +
                        $"WHERE [Id]={textBox1.Text}", connection);

                    try
                    {
                        connection.Open();
                        updateData.ExecuteNonQuery();
                        connection.Close();

                        LoadData();
                        MessageBox.Show("Диагноз успешно обновлен");

                        button1.Enabled = true;

                        textBox2.Enabled = false;
                        textBox3.Enabled = false;
                        textBox4.Enabled = false;

                        button2.Text = "Изменить диагноз";
                        button3.Text = "Удалить диагноз";
                    }
                    catch (Exception ex)
                    { MessageBox.Show(ex.Message); connection.Close(); }
                }
            }
        }

        private void button3_Click(object sender, EventArgs e)
        {
            if (button3.Text == "Удалить диагноз")
            {
                var dialogResult = MessageBox.Show($"Вы действительно хотите удалить диагноз " +
                    $"[{dataGridView1.Rows[dataGridView1.CurrentCell.RowIndex].Cells[1].Value.ToString()}]?", "Ветстанция", 
                    MessageBoxButtons.YesNo, MessageBoxIcon.Question);
                if (dialogResult == DialogResult.Yes)
                {
                    OleDbCommand deleteData = new OleDbCommand($"DELETE FROM [Диагнозы] " +
                        $"WHERE [Id]={textBox1.Text}", connection);

                    try
                    {
                        connection.Open();
                        deleteData.ExecuteNonQuery();
                        connection.Close();

                        LoadData();
                        MessageBox.Show("Диагноз успешно удален");

                        button1.Enabled = true;

                        textBox2.Enabled = false;
                        textBox3.Enabled = false;
                        textBox4.Enabled = false;

                        button2.Text = "Изменить диагноз";
                        button3.Text = "Удалить диагноз";
                    }
                    catch (Exception ex)
                    { MessageBox.Show(ex.Message); connection.Close(); }
                }

            }
            else
            {
                button1.Enabled = true;

                textBox2.Enabled = false;
                textBox3.Enabled = false;
                textBox4.Enabled = false;

                button2.Text = "Изменить диагноз";
                button3.Text = "Удалить диагноз";
                LoadData();

            }
        }

        private void button4_Click(object sender, EventArgs e)
        {
            this.Close();
        }
    }
}
