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
    public partial class AddPostav : Form
    {
        public AddPostav()
        {
            InitializeComponent();
        }

        OleDbConnection connection = new OleDbConnection(ConfigurationManager.ConnectionStrings["vetDB"].ConnectionString);


        private void button4_Click(object sender, EventArgs e)
        {
            this.Close();
        }

        private void AddPostav_Load(object sender, EventArgs e)
        {
            //Загрузка справочника препаратов

            {
                connection.Open();
                OleDbCommand command = new OleDbCommand("select * from [Препараты]", connection);
                OleDbDataAdapter SDA = new OleDbDataAdapter(command);
                DataTable dt = new DataTable();
                SDA.Fill(dt);
                connection.Close();

                dataGridView1.DataSource = dt;

                if (dataGridView1.Columns.Count > 0)
                {
                    dataGridView1.Columns[0].Width = 40;
                    dataGridView1.Columns[1].Width = 120;
                    dataGridView1.Columns[3].Visible = false;
                    dataGridView1.Columns[4].Visible = false;
                    dataGridView1.Columns[5].Visible = false;
                    dataGridView1.Columns[6].Visible = false;
                    dataGridView1.Columns[7].Visible = false;
                    dataGridView1.Columns[8].Visible = false;

                }
            }

            //Загрузка поставщиков
            {
                connection.Open();
                OleDbCommand command = new OleDbCommand("select [Сокращенное наименование] from [Поставщики]", connection);
                OleDbDataAdapter SDA = new OleDbDataAdapter(command);
                DataTable dt = new DataTable();
                SDA.Fill(dt);
                connection.Close();

                if (dt.Rows.Count > 0)
                {
                    comboBox1.Items.Clear();
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        comboBox1.Items.Add(dt.Rows[i][0].ToString());
                    }    
                }
            }
        }

        private void textBox1_TextChanged(object sender, EventArgs e)
        {
            if (textBox1.Text.Length > 0)
            {
                connection.Open();
                OleDbCommand command = new OleDbCommand($"select * from [Препараты] WHERE " +
                    $"([Вид препарата] LIKE '%{textBox1.Text}%') OR ([Название] LIKE '%{textBox1.Text}%') " +
                    $"OR ([Производитель] LIKE '%{textBox1.Text}%')", connection);
                OleDbDataAdapter SDA = new OleDbDataAdapter(command);
                DataTable dt = new DataTable();
                SDA.Fill(dt);
                connection.Close();

                dataGridView1.DataSource = dt;

                if (dataGridView1.Columns.Count > 0)
                {
                    dataGridView1.Columns[0].Width = 40;
                    dataGridView1.Columns[1].Width = 120;
                    dataGridView1.Columns[3].Visible = false;
                    dataGridView1.Columns[4].Visible = false;
                    dataGridView1.Columns[5].Visible = false;
                    dataGridView1.Columns[6].Visible = false;
                    dataGridView1.Columns[7].Visible = false;
                    dataGridView1.Columns[8].Visible = false;

                }
            }
            else
            {
                connection.Open();
                OleDbCommand command = new OleDbCommand("select * from [Препараты]", connection);
                OleDbDataAdapter SDA = new OleDbDataAdapter(command);
                DataTable dt = new DataTable();
                SDA.Fill(dt);
                connection.Close();

                dataGridView1.DataSource = dt;

                if (dataGridView1.Columns.Count > 0)
                {
                    dataGridView1.Columns[0].Width = 40;
                    dataGridView1.Columns[1].Width = 120;
                    dataGridView1.Columns[3].Visible = false;
                    dataGridView1.Columns[4].Visible = false;
                    dataGridView1.Columns[5].Visible = false;
                    dataGridView1.Columns[6].Visible = false;
                    dataGridView1.Columns[7].Visible = false;
                    dataGridView1.Columns[8].Visible = false;

                }
            }
        }

        private void dataGridView1_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            int currentRow = dataGridView1.CurrentCell.RowIndex;

            double checkChoice = 0;
            for (int i = 0; i < dataGridView2.Rows.Count; i++)
            {
                if (dataGridView1.Rows[currentRow].Cells[1].Value.ToString() == dataGridView2.Rows[i].Cells[1].Value.ToString() &&
                    dataGridView1.Rows[currentRow].Cells[2].Value.ToString() == dataGridView2.Rows[i].Cells[2].Value.ToString() &&
                    dataGridView1.Rows[currentRow].Cells[3].Value.ToString() == dataGridView2.Rows[i].Cells[3].Value.ToString() &&
                    dataGridView1.Rows[currentRow].Cells[4].Value.ToString() == dataGridView2.Rows[i].Cells[4].Value.ToString() &&
                    dataGridView1.Rows[currentRow].Cells[5].Value.ToString() == dataGridView2.Rows[i].Cells[5].Value.ToString())
                {
                    checkChoice = 1;
                }
            }

            if (checkChoice == 0)
            {
                dataGridView2.Rows.Add();
                dataGridView2.Rows[dataGridView2.Rows.Count - 1].Cells[0].Value = dataGridView2.Rows.Count;
                dataGridView2.Rows[dataGridView2.Rows.Count - 1].Cells[1].Value = dataGridView1.Rows[currentRow].Cells[1].Value.ToString();
                dataGridView2.Rows[dataGridView2.Rows.Count - 1].Cells[2].Value = dataGridView1.Rows[currentRow].Cells[2].Value.ToString();
                dataGridView2.Rows[dataGridView2.Rows.Count - 1].Cells[3].Value = dataGridView1.Rows[currentRow].Cells[3].Value.ToString();
                dataGridView2.Rows[dataGridView2.Rows.Count - 1].Cells[4].Value = dataGridView1.Rows[currentRow].Cells[4].Value.ToString();
                dataGridView2.Rows[dataGridView2.Rows.Count - 1].Cells[5].Value = dataGridView1.Rows[currentRow].Cells[5].Value.ToString();
                dataGridView2.Rows[dataGridView2.Rows.Count - 1].Cells[6].Value = dataGridView1.Rows[currentRow].Cells[6].Value.ToString();
                dataGridView2.Rows[dataGridView2.Rows.Count - 1].Cells[7].Value = dataGridView1.Rows[currentRow].Cells[7].Value.ToString();
                dataGridView2.Rows[dataGridView2.Rows.Count - 1].Cells[8].Value = "0";
                dataGridView2.Rows[dataGridView2.Rows.Count - 1].Cells[9].Value = dataGridView1.Rows[currentRow].Cells[8].Value.ToString();
            }
            else
            {
                MessageBox.Show("Выбранный препарат уже добавлен в поставку!", "Ветклиника", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            
            
        }

        private void button1_Click(object sender, EventArgs e)
        {
            int currentRow = dataGridView2.CurrentCell.RowIndex;
            dataGridView2.Rows.RemoveAt(currentRow);
            for (int i = 0; i < dataGridView2.Rows.Count; i++)
            {
                dataGridView2.Rows[i].Cells[0].Value = (i + 1).ToString();
            }
        }

        private void button2_Click(object sender, EventArgs e)
        {
            dataGridView2.Rows.Clear();
        }

        private void button5_Click(object sender, EventArgs e)
        {
            SpravPostav spravPostav = new SpravPostav();
            spravPostav.Show();
        }

        private void button3_Click(object sender, EventArgs e)
        {
            //Оформление поставки
            OleDbCommand addPostav = new OleDbCommand($"INSERT INTO [История поставок] (Поставщик, Дата) " +
                $"VALUES ('{comboBox1.Text}', '{DateTime.Now.ToShortDateString()}')", connection);

            try
            {
                connection.Open();
                addPostav.ExecuteNonQuery();
                connection.Close();

                

                //Сохранение поставленных препаратов

                //Получение № последней поставки
                {
                    connection.Open();
                    OleDbCommand getNumberLastPostav = new OleDbCommand("SELECT Id FROM [История поставок] ORDER BY Id DESC", connection);
                    OleDbDataAdapter oDA = new OleDbDataAdapter(getNumberLastPostav);
                    DataTable historyPostav = new DataTable();
                    oDA.Fill(historyPostav);
                    connection.Close();

                    int numberPostav = Convert.ToInt32(historyPostav.Rows[0][0].ToString());

                    for (int i = 0; i < dataGridView2.Rows.Count; i++)
                    {
                        OleDbCommand addPostavPreparat = new OleDbCommand("INSERT INTO [Поставки] " +
                            "(Поставка, [Вид препарата], [Название], Производитель, [Форма выпуска], Дозировка, [Единица дозировки], " +
                            "[Срок годности (дней)], Количество, [Единица измерения], Дата) VALUES " +
                            $"({numberPostav.ToString()}, " +
                            $"'{dataGridView2.Rows[i].Cells[1].Value.ToString()}', " +
                            $"'{dataGridView2.Rows[i].Cells[2].Value.ToString()}', " +
                            $"'{dataGridView2.Rows[i].Cells[3].Value.ToString()}', " +
                            $"'{dataGridView2.Rows[i].Cells[4].Value.ToString()}', " +
                            $"{dataGridView2.Rows[i].Cells[5].Value.ToString()}, " +
                            $"'{dataGridView2.Rows[i].Cells[6].Value.ToString()}', " +
                            $"{dataGridView2.Rows[i].Cells[7].Value.ToString()}, " +
                            $"{dataGridView2.Rows[i].Cells[8].Value.ToString()}, " +
                            $"'{dataGridView2.Rows[i].Cells[9].Value.ToString()}', " +
                            $"'{DateTime.Now.ToShortDateString()}')", connection);
                        
                        try
                        {
                            connection.Open();
                            addPostavPreparat.ExecuteNonQuery();
                            connection.Close();

                        }
                        catch (Exception ex)
                        {
                            MessageBox.Show(ex.Message);
                            connection.Close();
                        }
                    }

                    MessageBox.Show("Поставка успешно оформлена", "Ветклиника", MessageBoxButtons.OK);

                    //Обновление количества препаратов на складе
                    {
                        for (int i = 0; i < dataGridView2.Rows.Count; i++)
                        {
                            OleDbCommand addPreparatToSklad = new OleDbCommand("INSERT INTO [Склад] " +
                                "([Вид препарата], Название, Производитель, [Форма выпуска], Дозировка, [Единица дозировки], " +
                                "[Срок годности], Количество, [Единица измерения]) VALUES " +
                                $"('{dataGridView2.Rows[i].Cells[1].Value.ToString()}', " +
                                $"'{dataGridView2.Rows[i].Cells[2].Value.ToString()}', " +
                                $"'{dataGridView2.Rows[i].Cells[3].Value.ToString()}', " +
                                $"'{dataGridView2.Rows[i].Cells[4].Value.ToString()}', " +
                                $"{dataGridView2.Rows[i].Cells[5].Value.ToString()}, " +
                                $"'{dataGridView2.Rows[i].Cells[6].Value.ToString()}', " +
                                $"'{DateTime.Now.AddDays(Convert.ToDouble(dataGridView2.Rows[i].Cells[7].Value.ToString())).ToShortDateString()}', " +
                                $"{dataGridView2.Rows[i].Cells[8].Value.ToString()}, " +
                                $"'{dataGridView2.Rows[i].Cells[9].Value.ToString()}')", connection);

                            try
                            {
                                connection.Open();
                                addPreparatToSklad.ExecuteNonQuery();
                                connection.Close();

                            }
                            catch (Exception ex)
                            {
                                MessageBox.Show(ex.Message);
                                connection.Close();
                            }
                        }

                        MessageBox.Show("Препараты успешно добавлены на склад", "Ветклиника");
                        this.Close();

                        Sklad sklad = new Sklad();
                        sklad.Activate();
                    }

                }
                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
                connection.Close();
            }
        }
    }
}
