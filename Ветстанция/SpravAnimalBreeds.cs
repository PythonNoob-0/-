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
    public partial class SpravAnimalBreeds : Form
    {
        public SpravAnimalBreeds()
        {
            InitializeComponent();
        }

        OleDbConnection connection = new OleDbConnection(ConfigurationManager.ConnectionStrings["vetDB"].ConnectionString);
        double update = 0;

        void LoadData()
        {
            connection.Open();
            OleDbCommand command = new OleDbCommand("Select * from [Породы животных]", connection);
            OleDbDataAdapter SDA = new OleDbDataAdapter(command);
            DataTable dt = new DataTable();
            SDA.Fill(dt);
            connection.Close();

            dataGridView1.DataSource = dt;

            if (dt.Rows.Count > 0)
            {
                textBox3.Text = dataGridView1.Rows[0].Cells[0].Value.ToString();
                comboBox1.Text = dataGridView1.Rows[0].Cells[1].Value.ToString();
                textBox1.Text = dataGridView1.Rows[0].Cells[2].Value.ToString();
            }

            {
                //Загрузка видов животных
                connection.Open();
                OleDbCommand getData = new OleDbCommand("Select [Название] from [Виды животных]", connection);
                OleDbDataAdapter SDA1 = new OleDbDataAdapter(getData);
                DataTable typeAnimals = new DataTable();
                SDA1.Fill(typeAnimals);
                connection.Close();

                comboBox1.Items.Clear();
                for (int i = 0; i < typeAnimals.Rows.Count; i++)
                {
                    comboBox1.Items.Add(typeAnimals.Rows[i][0].ToString());
                }
                
            }
            
        }

        private void SpravAnimalBreeds_Load(object sender, EventArgs e)
        {
            LoadData();
        }

        private void button4_Click(object sender, EventArgs e)
        {
            if (button3.Text == "Изменить породу")
            {
                textBox1.Enabled = true;
                comboBox1.Enabled = true;
                button4.Enabled = false;

                button3.Text = "Сохранить";
                button1.Text = "Отменить";

                textBox1.Text = "";

                update = 0;

            }
        }

        private void button3_Click(object sender, EventArgs e)
        {
            if (button3.Text == "Изменить породу")
            {
                textBox1.Enabled = true;
                comboBox1.Enabled = true;
                button4.Enabled = false;

                button3.Text = "Сохранить";
                button1.Text = "Отменить";

                update = 1;
            }
            else
            {
                if (update == 0)
                //Добавление породы
                {
                    //Проверка, чтобы имя породы было введено
                    if (textBox1.Text.Length > 0)
                    {
                        OleDbCommand addData = new OleDbCommand("INSERT INTO [Породы животных] ([Вид], [Название]) " +
                            $"VALUES ('{comboBox1.Text}', '{textBox1.Text}')", connection);

                        try
                        {
                            connection.Open();
                            addData.ExecuteNonQuery();
                            connection.Close();

                            MessageBox.Show("Порода успешно добавлена");
                            LoadData();

                            textBox1.Enabled = false;
                            comboBox1.Enabled = false;
                            button4.Enabled = true;


                            button3.Text = "Изменить породу";
                            button1.Text = "Удалить породу";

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
                //Изменение породы
                {
                    OleDbCommand updateData = new OleDbCommand($"UPDATE [Породы животных] SET [Название]='{textBox1.Text}', " +
                        $"[Вид]='{comboBox1.Text}' " +
                            $"WHERE [Id]={textBox3.Text}", connection);

                    try
                    {
                        connection.Open();
                        updateData.ExecuteNonQuery();
                        connection.Close();

                        MessageBox.Show("Порода успешно обновлена");
                        LoadData();

                        textBox1.Enabled = false;
                        comboBox1 .Enabled = false;
                        button4.Enabled = true;

                        button3.Text = "Изменить породу";
                        button1.Text = "Удалить породу";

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

        private void button1_Click(object sender, EventArgs e)
        {
            if (button1.Text == "Удалить породу")
            {
                //Удаление породы
                if (textBox3.Text.Length > 0)
                {
                    var dialogResult = MessageBox.Show("Вы действительно хотите удалить породу животных " +
                        $"[{textBox1.Text}]?", "Ветстанция", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
                    if (dialogResult == DialogResult.Yes)
                    {
                        OleDbCommand deleteData = new OleDbCommand($"DELETE FROM [Породы животных] " +
                                                    $"WHERE [Id]='{textBox3.Text}'", connection);

                        try
                        {
                            connection.Open();
                            deleteData.ExecuteNonQuery();
                            connection.Close();

                            MessageBox.Show("Порода успешно удален");
                            LoadData();

                            textBox1.Enabled = false;
                            button4.Enabled = true;

                            button3.Text = "Изменить породу";
                            button1.Text = "Удалить породу";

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

        private void dataGridView1_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            textBox3.Text = dataGridView1.Rows[dataGridView1.CurrentCell.RowIndex].Cells[0].Value.ToString();
            comboBox1.Text = dataGridView1.Rows[dataGridView1.CurrentCell.RowIndex].Cells[1].Value.ToString();
            textBox1.Text = dataGridView1.Rows[dataGridView1.CurrentCell.RowIndex].Cells[2].Value.ToString();
        }

        private void button2_Click(object sender, EventArgs e)
        {
            this.Close();
        }
    }
}
