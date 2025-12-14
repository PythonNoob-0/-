using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Data.OleDb;
using System.Configuration;

namespace Ветстанция
{
    public partial class SpravTypeAnimals : Form
    {
        public SpravTypeAnimals()
        {
            InitializeComponent();
        }

        SqlConnection con = new SqlConnection(@"Data Source=(LocalDB)\MSSQLLocalDB;AttachDbFilename=" + @AppDomain.CurrentDomain.BaseDirectory + @"Vet.mdf;Integrated Security=True");
        
        OleDbConnection connection = new OleDbConnection(ConfigurationManager.ConnectionStrings["vetDB"].ConnectionString);
        double update = 0;

        void LoadData()
        {
            connection.Open();
            OleDbCommand command = new OleDbCommand("Select * from [Виды животных]", connection);
            OleDbDataAdapter SDA = new OleDbDataAdapter(command);
            DataTable dt = new DataTable();
            SDA.Fill(dt);
            connection.Close();

            dataGridView1.DataSource = dt;

            if (dt.Rows.Count > 0)
            {
                textBox3.Text = dataGridView1.Rows[0].Cells[0].Value.ToString();
                textBox1.Text = dataGridView1.Rows[0].Cells[1].Value.ToString();
            }
        }

        private void SpravTypeAnimals_Load(object sender, EventArgs e)
        {
            LoadData();
        }

        private void button2_Click(object sender, EventArgs e)
        {
            this.Close();
        }

        //Активация режима добавления вида
        private void button4_Click(object sender, EventArgs e)
        {
            if (button3.Text == "Изменить вид")
            {
                textBox1.Enabled = true;
                button4.Enabled = false;

                button3.Text = "Сохранить";
                button1.Text = "Отменить";

                textBox1.Text = "";

                update = 0;

            }
        }

        private void button3_Click(object sender, EventArgs e)
        {
            if (button3.Text == "Изменить вид")
            {
                textBox1.Enabled = true;
                button4.Enabled = false;

                button3.Text = "Сохранить";
                button1.Text = "Отменить";

                update = 1;
            }
            else
            {
                if (update == 0)
                //Добавление вида
                {
                    //Проверка, чтобы имя вида было введено
                    if (textBox1.Text.Length>0)
                    {
                        OleDbCommand addData = new OleDbCommand("INSERT INTO [Виды животных] ([Название]) " +
                            $"VALUES ('{textBox1.Text}')", connection);
                        
                        try
                        {
                            connection.Open();
                            addData.ExecuteNonQuery();
                            connection.Close();

                            MessageBox.Show("Вид успешно добавлен");
                            LoadData();

                            textBox1.Enabled = false;
                            button4.Enabled = true;

                            button3.Text = "Изменить вид";
                            button1.Text = "Удалить вид";

                            if (dataGridView1.Rows.Count > 0)
                            {
                                textBox3.Text = dataGridView1.Rows[0].Cells[0].Value.ToString();
                                textBox1.Text = dataGridView1.Rows[0].Cells[1].Value.ToString();
                            }
                        }
                        catch (Exception ex)
                        { MessageBox.Show(ex.Message); connection.Close(); }
                    }
                }
                else
                //Изменение вида
                {
                    OleDbCommand updateData = new OleDbCommand($"UPDATE [Виды животных] SET [Название]='{textBox1.Text}' " +
                            $"WHERE [Id]={textBox3.Text}", connection);

                    try
                    {
                        connection.Open();
                        updateData.ExecuteNonQuery();
                        connection.Close();

                        MessageBox.Show("Вид успешно обновлен");
                        LoadData();

                        textBox1.Enabled =false;
                        button4.Enabled=true;

                        button3.Text = "Изменить вид";
                        button1.Text = "Удалить вид";

                        if (dataGridView1.Rows.Count > 0)
                        {
                            textBox3.Text = dataGridView1.Rows[0].Cells[0].Value.ToString();
                            textBox1.Text = dataGridView1.Rows[0].Cells[1].Value.ToString();
                        }
                    }
                    catch (Exception ex)
                    { MessageBox.Show(ex.Message); connection.Close(); }
                }
            }
        }

        private void dataGridView1_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            
                textBox3.Text = dataGridView1.Rows[dataGridView1.CurrentCell.RowIndex].Cells[0].Value.ToString();
                textBox1.Text = dataGridView1.Rows[dataGridView1.CurrentCell.RowIndex].Cells[1].Value.ToString();
            
        }

        private void button1_Click(object sender, EventArgs e)
        {
            if (button1.Text == "Удалить вид")
            {
                //Удаление вида
                if (textBox3.Text.Length>0)
                {
                    var dialogResult = MessageBox.Show("Вы действительно хотите удалить вид животных " +
                        $"[{textBox1.Text}]?", "Ветстанция", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
                    if (dialogResult == DialogResult.Yes)
                    {
                        OleDbCommand deleteData = new OleDbCommand($"DELETE FROM [Виды животных] " +
                                                    $"WHERE [Id]='{textBox3.Text}'", connection);

                        try
                        {
                            connection.Open();
                            deleteData.ExecuteNonQuery();
                            connection.Close();

                            MessageBox.Show("Вид успешно удален");
                            LoadData();

                            textBox1.Enabled = false;
                            button4.Enabled = true;

                            button3.Text = "Изменить вид";
                            button1.Text = "Удалить вид";

                            if (dataGridView1.Rows.Count > 0)
                            {
                                textBox3.Text = dataGridView1.Rows[0].Cells[0].Value.ToString();
                                textBox1.Text = dataGridView1.Rows[0].Cells[1].Value.ToString();
                            }
                        }
                        catch (Exception ex)
                        { MessageBox.Show(ex.Message); connection.Close(); }
                    }
                    
                }
                
            }
            else
            {
                textBox1.Enabled = false;
                button4.Enabled = true;

                button3.Text = "Изменить вид";
                button1.Text = "Удалить вид";

                if (dataGridView1.Rows.Count > 0)
                {
                    textBox3.Text = dataGridView1.Rows[0].Cells[0].Value.ToString();
                    textBox1.Text = dataGridView1.Rows[0].Cells[1].Value.ToString();
                }
            }
        }
    }
}
