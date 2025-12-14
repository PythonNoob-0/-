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
    public partial class AddRashodPreparat : Form
    {
        public AddRashodPreparat()
        {
            InitializeComponent();
        }

        OleDbConnection connection = new OleDbConnection(ConfigurationManager.ConnectionStrings["vetDB"].ConnectionString);

        public string article = "1";

        double countPreparat = 0;

        public void LoadData()
        {
            {
                connection.Open();
                OleDbCommand getData = new OleDbCommand($"SELECT * FROM Склад WHERE Артикул={article}", connection);
                OleDbDataAdapter oDA = new OleDbDataAdapter(getData);
                DataTable dataTable = new DataTable();
                oDA.Fill(dataTable);
                connection.Close();

                textBox1.Text = dataTable.Rows[0][1].ToString();
                textBox2.Text = dataTable.Rows[0][2].ToString();
                textBox3.Text = dataTable.Rows[0][3].ToString();
                textBox4.Text = dataTable.Rows[0][5].ToString();
                textBox5.Text = dataTable.Rows[0][6].ToString();
                textBox6.Text = dataTable.Rows[0][7].ToString();
                textBox7.Text = dataTable.Rows[0][8].ToString();
                textBox8.Text = dataTable.Rows[0][9].ToString();
                textBox9.Text = dataTable.Rows[0][4].ToString();

                countPreparat = Convert.ToDouble(dataTable.Rows[0][8].ToString());
            }

            {
                connection.Open();
                OleDbCommand getData = new OleDbCommand($"SELECT ФИО FROM Сотрудники WHERE (Должность LIKE '%врач%') OR (Должность LIKE '%ветерин%')", connection);
                OleDbDataAdapter oDA = new OleDbDataAdapter(getData);
                DataTable dataTable = new DataTable();
                oDA.Fill(dataTable);
                connection.Close();

                if (dataTable.Rows.Count > 0)
                {
                    comboBox1.Items.Clear();
                    for (int i = 0; i < dataTable.Rows.Count; i++)
                    {
                        comboBox1.Items.Add(dataTable.Rows[i][0].ToString());
                    }
                }
            }

            {
                connection.Open();
                OleDbCommand getData = new OleDbCommand($"SELECT Вид, Порода, Кличка FROM Пациенты", connection);
                OleDbDataAdapter oDA = new OleDbDataAdapter(getData);
                DataTable dataTable = new DataTable();
                oDA.Fill(dataTable);
                connection.Close();

                if (dataTable.Rows.Count > 0)
                {
                    comboBox2.Items.Clear();
                    for (int i = 0; i < dataTable.Rows.Count; i++)
                    {
                        comboBox2.Items.Add($"{dataTable.Rows[i][0].ToString()} {dataTable.Rows[i][1].ToString()} {dataTable.Rows[i][2].ToString()}");
                    }
                }
            }



        }

        private void AddRashodPreparat_Load(object sender, EventArgs e)
        {
            
        }

        private void button2_Click(object sender, EventArgs e)
        {
            this.Close();
        }

        private void button1_Click(object sender, EventArgs e)
        {
            //Добавление выдачи препарата
            {
                OleDbCommand oleDbCommand = new OleDbCommand("INSERT INTO [История выдачи препаратов] ([Вид препарата], Название, Производитель, [Форма выпуска], " +
                    "Дозировка, [Единица дозировки], [Срок годности], Количество, [Единица измерения], Специалист, Пациент, Дата) VALUES " +
                    $"('{textBox1.Text}', '{textBox2.Text}', '{textBox3.Text}', '{textBox9.Text}', {textBox4.Text}, '{textBox5.Text}', '{textBox6.Text}', " +
                    $"{textBox7.Text}, '{textBox8.Text}', '{comboBox1.Text}', '{comboBox2.Text}', '{DateTime.Now.ToShortDateString()}')", connection);

                try
                {
                    connection.Open();
                    oleDbCommand.ExecuteNonQuery();
                    connection.Close();

                    MessageBox.Show("Выдача препарата успешно оформлена", "Ветклиника");

                    //Обновление количества препаратов на складе
                    {
                        if (Convert.ToDouble(textBox7.Text) == countPreparat)
                        {
                            OleDbCommand deletePreparat = new OleDbCommand($"DELETE FROM Склад WHERE Артикул={article}", connection);

                            connection.Open();
                            deletePreparat.ExecuteNonQuery();
                            connection.Close();
                        }
                        else
                        {
                            double minusPreparat = Convert.ToDouble(textBox7.Text);
                            double newCountPreparat = countPreparat - minusPreparat;

                            OleDbCommand updateCountPreparatToSklad = new OleDbCommand($"UPDATE [Склад] SET Количество={newCountPreparat.ToString()} " +
                                $"WHERE Артикул={article}", connection);
                            connection.Open();
                            updateCountPreparatToSklad.ExecuteNonQuery();
                            connection.Close();
                        }
                    }

                    this.Close();

                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message);
                    connection.Close();
                }
            }
            
        }

        private void AddRashodPreparat_Activated(object sender, EventArgs e)
        {
       
        }
    }
}
