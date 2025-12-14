using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Data.OleDb;
using System.Configuration;

namespace Ветстанция
{
    public partial class SpravPostav : Form
    {
        public SpravPostav()
        {
            InitializeComponent();
        }

        OleDbConnection connection = new OleDbConnection(ConfigurationManager.ConnectionStrings["vetDB"].ConnectionString);
        int update = 0;
        int currentCell = 0;

        void LoadData()
        {
            connection.Open();
            dataGridView1.DataSource = null;
            OleDbCommand command = new OleDbCommand("select * from [Поставщики]", connection);
            OleDbDataAdapter SDA = new OleDbDataAdapter(command);
            DataTable dt = new DataTable();
            SDA.Fill(dt);
            connection.Close();

            dataGridView1.DataSource = dt;
            if (dataGridView1.Columns.Count > 0 )
            {
                dataGridView1.Columns[0].Width = 40;
            }
            

            if (dataGridView1.Rows.Count>0)
            {
                textBox1.Text = dataGridView1.Rows[0].Cells[1].Value.ToString();
                textBox2.Text = dataGridView1.Rows[0].Cells[2].Value.ToString();
                maskedTextBox1.Text = dataGridView1.Rows[0].Cells[3].Value.ToString();
            }
        }

        private void SpravPostav_Load(object sender, EventArgs e)
        {
            LoadData();
            
        }

        private void dataGridView1_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            textBox1.Text = dataGridView1.Rows[dataGridView1.CurrentCell.RowIndex].Cells[1].Value.ToString();
            textBox2.Text = dataGridView1.Rows[dataGridView1.CurrentCell.RowIndex].Cells[2].Value.ToString();
            maskedTextBox1.Text = dataGridView1.Rows[dataGridView1.CurrentCell.RowIndex].Cells[3].Value.ToString();

            currentCell = Convert.ToInt32(dataGridView1.Rows[dataGridView1.CurrentCell.RowIndex].Cells[0].Value.ToString());
        }

        private void button1_Click(object sender, EventArgs e)
        {
            if (button2.Text == "Изменить поставщика")
            {
                update = 0;

                textBox1.Enabled = true;
                textBox2.Enabled = true;
                maskedTextBox1.Enabled = true;

                textBox1.Text = "";
                textBox2.Text = "";
                maskedTextBox1.Text = "";

                button1.Enabled = false;
                button2.Text = "Сохранить";
                button3.Text = "Отменить";
            }
        }

        private void button2_Click(object sender, EventArgs e)
        {
            if (button2.Text == "Изменить поставщика")
            {
                update = 1;

                textBox1.Enabled = true;
                textBox2.Enabled = true;
                maskedTextBox1.Enabled = true;

                button1.Enabled = false;
                button2.Text = "Сохранить";
                button3.Text = "Отменить";
            }
            else
            {
                if (update == 0)
                //Добавление поставщика
                {
                    try
                    {
                        connection.Open();
                        OleDbCommand command = new OleDbCommand("INSERT INTO [Поставщики] ([Полное наименование], [Сокращенное наименование], Телефон) " +
                            $"VALUES ('{textBox1.Text}', '{textBox2.Text}', '{maskedTextBox1.Text}')", connection);
                        command.ExecuteNonQuery();
                        connection.Close();

                        MessageBox.Show("Поставщик успешно добавлен");
                        LoadData();

                        textBox1.Enabled = false;
                        textBox2.Enabled = false;
                        maskedTextBox1.Enabled = false;

                        button1.Enabled = true;
                        button2.Text = "Изменить поставщика";
                        button3.Text = "Удалить поставщика";
                    }
                    catch (Exception ex)
                    { MessageBox.Show(ex.Message); connection.Close();  }
                    

                }
                //Изменение поставщика
                else
                {
                    try
                    {
                        connection.Open();
                        OleDbCommand command = new OleDbCommand($"UPDATE [Поставщики] SET [Полное наименование]='{textBox1.Text}', " +
                            $"[Сокращенное наименование]='{textBox2.Text}', Телефон='{maskedTextBox1.Text}' " +
                            $"WHERE [Id]={currentCell.ToString()}", connection);
                        command.ExecuteNonQuery();
                        connection.Close();

                        MessageBox.Show("Поставщик успешно обновлен");
                        LoadData();

                        textBox1.Enabled = false;
                        textBox2.Enabled = false;
                        maskedTextBox1.Enabled = false;

                        button1.Enabled = true;
                        button2.Text = "Изменить поставщика";
                        button3.Text = "Удалить поставщика";
                    }
                    catch (Exception ex)
                    { MessageBox.Show(ex.Message); connection.Close(); }
                }
            }
        }

        private void button3_Click(object sender, EventArgs e)
        {
            if (button3.Text == "Удалить поставщика")
            {
                var dialogResult = MessageBox.Show($"Вы действительно хотите удалить поставщика №{currentCell.ToString()}", "Ветклиника",
                    MessageBoxButtons.YesNo, MessageBoxIcon.Question);

                if (dialogResult == DialogResult.Yes)
                {
                    try
                    {
                        OleDbCommand deleteData = new OleDbCommand($"DELETE FROM [Поставщики] WHERE [Id]={currentCell.ToString()}", connection);
                        connection.Open();
                        deleteData.ExecuteNonQuery();
                        connection.Close();

                        MessageBox.Show("Поставщик успешно удален");
                        LoadData();

                        textBox1.Enabled = false;
                        textBox2.Enabled = false;
                        maskedTextBox1.Enabled = false;

                        button1.Enabled = true;
                        button2.Text = "Изменить поставщика";
                        button3.Text = "Удалить поставщика";
                    }
                    catch (Exception ex)
                    { MessageBox.Show(ex.Message); connection.Close(); }
                }
            }
            else
            {
                textBox1.Enabled = false;
                textBox2.Enabled = false;
                maskedTextBox1.Enabled = false;

                button1.Enabled = true;
                button2.Text = "Изменить поставщика";
                button3.Text = "Удалить поставщика";

            }
        }
    }
}
