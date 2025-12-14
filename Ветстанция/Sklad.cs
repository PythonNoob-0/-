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
    public partial class Sklad : Form
    {
        public Sklad()
        {
            InitializeComponent();
        }

        OleDbConnection connection = new OleDbConnection(ConfigurationManager.ConnectionStrings["vetDB"].ConnectionString);
        public string sotr = "Меджитов Владислав Эльдарович";

        void LoadData()
        {
            connection.Open();
            OleDbCommand command = new OleDbCommand("select * from Склад", connection);
            OleDbDataAdapter SDA = new OleDbDataAdapter(command);
            DataTable dt = new DataTable();
            SDA.Fill(dt);
            connection.Close();

            dataGridView1.DataSource = dt;
            dataGridView1.Columns[0].Width = 40;
        }

        private void Sklad_Load(object sender, EventArgs e)
        {
            LoadData();
            if (comboBox1.Items.Count > 0)
            {
                comboBox1.SelectedIndex = 0;
            }
        }

        private void вернутьсяНаГлавнуюToolStripMenuItem_Click(object sender, EventArgs e)
        {
            this.Close();
            Form1 f1 = new Form1();
            f1.Show();
        }

        private void Sklad_FormClosed(object sender, FormClosedEventArgs e)
        {
            Form1 f1 = new Form1();
            f1.Show();
        }

        private void сменитьПользователяToolStripMenuItem_Click(object sender, EventArgs e)
        {
            this.Close();

            Form1 f1 = new Form1();
            f1.Hide();

            Vhod f2 = new Vhod();
            f2.ShowDialog();
        }

        private void выходИзПриложенияToolStripMenuItem_Click(object sender, EventArgs e)
        {
            Environment.Exit(0);    
        }

        private void textBox1_TextChanged(object sender, EventArgs e)
        {
            if (textBox1.Text.Length > 0)
            {
                connection.Open();
                OleDbCommand command = new OleDbCommand($"select * from Склад WHERE " +
                    $" ([Название] LIKE '%{textBox1.Text}%') ", connection);
                OleDbDataAdapter SDA = new OleDbDataAdapter(command);
                DataTable dt = new DataTable();
                SDA.Fill(dt);
                connection.Close();

                dataGridView1.DataSource = dt;
                dataGridView1.Columns[0].Width = 40;
            }
            else
            {
                LoadData();
            }
            
        }

        private void comboBox1_SelectedIndexChanged(object sender, EventArgs e)
        {
            switch (comboBox1.Text)
            {
                case "Виды препаратов":
                    {
                        connection.Open();
                        OleDbCommand command = new OleDbCommand($"select [Название] from [Виды препаратов]", connection);
                        OleDbDataAdapter SDA = new OleDbDataAdapter(command);
                        DataTable dt = new DataTable();
                        SDA.Fill(dt);
                        connection.Close();

                        comboBox2.Items.Clear();
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            comboBox2.Items.Add(dt.Rows[i][0].ToString());
                        }
                    }
                    
                    break;
                case "Сроки годности":
                    comboBox2.Items.Clear();
                    comboBox2.Items.Add("Срок годности менее 10 дней");
                    comboBox2.Items.Add("Срок годности менее 30 дней");
                    comboBox2.Items.Add("Срок годности более 30 дней");
                    comboBox2.Items.Add("Срок годности более 60 дней");

                    break;
                case "Количество":
                    comboBox2.Items.Clear();
                    comboBox2.Items.Add("Количество меньше 10");
                    comboBox2.Items.Add("Количество меньше 20");
                    comboBox2.Items.Add("Количество больше 10");
                    comboBox2.Items.Add("Количество больше 50");
                    comboBox2.Items.Add("Количество больше 100");

                    break;
                case "Производители":
                    {
                        connection.Open();
                        OleDbCommand command = new OleDbCommand($"select [Краткое наименование] from [Производители препаратов]", connection);
                        OleDbDataAdapter SDA = new OleDbDataAdapter(command);
                        DataTable dt = new DataTable();
                        SDA.Fill(dt);
                        connection.Close();

                        comboBox2.Items.Clear();
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            comboBox2.Items.Add(dt.Rows[i][0].ToString());
                        }
                    }
                    
                    break;
            }
        }

        private void comboBox2_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        private void button5_Click(object sender, EventArgs e)
        {
            if (comboBox2.Text.Length > 0)
            {
                switch (comboBox1.Text)
                {
                    case "Виды препаратов":
                        {
                            connection.Open();
                            OleDbCommand command = new OleDbCommand($"select * from Склад " +
                                $"WHERE [Вид препарата]='{comboBox2.Text}'", connection);
                            OleDbDataAdapter SDA = new OleDbDataAdapter(command);
                            DataTable dt = new DataTable();
                            SDA.Fill(dt);
                            connection.Close();

                            dataGridView1.DataSource = dt;
                            dataGridView1.Columns[0].Width = 40;
                        }
                        

                        break;
                    case "Сроки годности":
                        {

                        }

                        break;
                    case "Количество":
                        {
                            switch (comboBox2.Text)
                            {
                                
                                case "Количество меньше 10":
                                    {
                                        connection.Open();
                                        OleDbCommand getFilterData = new OleDbCommand($"select * from Склад " +
                                            $"WHERE [Количество]<{10}", connection);
                                        OleDbDataAdapter SDA1 = new OleDbDataAdapter(getFilterData);
                                        DataTable dataTable = new DataTable();
                                        SDA1.Fill(dataTable);
                                        connection.Close();

                                        dataGridView1.DataSource = dataTable;
                                        dataGridView1.Columns[0].Width = 40;
                                    }
                                    break;
                                case "Количество меньше 20":
                                    {
                                        connection.Open();
                                        OleDbCommand getFilterData = new OleDbCommand($"select * from Склад " +
                                            $"WHERE [Количество]<{20}", connection);
                                        OleDbDataAdapter SDA1 = new OleDbDataAdapter(getFilterData);
                                        DataTable dataTable = new DataTable();
                                        SDA1.Fill(dataTable);
                                        connection.Close();

                                        dataGridView1.DataSource = dataTable;
                                        dataGridView1.Columns[0].Width = 40;
                                    }
                                    break;
                                case "Количество больше 10":
                                    {
                                        connection.Open();
                                        OleDbCommand getFilterData = new OleDbCommand($"select * from Склад " +
                                            $"WHERE [Количество]>{10}", connection);
                                        OleDbDataAdapter SDA1 = new OleDbDataAdapter(getFilterData);
                                        DataTable dataTable = new DataTable();
                                        SDA1.Fill(dataTable);
                                        connection.Close();

                                        dataGridView1.DataSource = dataTable;
                                        dataGridView1.Columns[0].Width = 40;
                                    }
                                    break;
                                case "Количество больше 50":
                                    {
                                        connection.Open();
                                        OleDbCommand getFilterData = new OleDbCommand($"select * from Склад " +
                                            $"WHERE [Количество]>{50}", connection);
                                        OleDbDataAdapter SDA1 = new OleDbDataAdapter(getFilterData);
                                        DataTable dataTable = new DataTable();
                                        SDA1.Fill(dataTable);
                                        connection.Close();

                                        dataGridView1.DataSource = dataTable;
                                        dataGridView1.Columns[0].Width = 40;
                                    }
                                    break;
                            }
                            
                        }
                        
                        break;
                    case "Производители":
                        {
                            connection.Open();
                            OleDbCommand command = new OleDbCommand($"select * from Склад " +
                                $"WHERE [Производитель]='{comboBox2.Text}'", connection);
                            OleDbDataAdapter SDA = new OleDbDataAdapter(command);
                            DataTable dt = new DataTable();
                            SDA.Fill(dt);
                            connection.Close();

                            dataGridView1.DataSource = dt;
                            dataGridView1.Columns[0].Width = 40;
                        }

                        break;
                }
            }
        }

        private void button6_Click(object sender, EventArgs e)
        {
            LoadData();
        }

        private void button1_Click(object sender, EventArgs e)
        {
            AddPostav addPostav = new AddPostav();
            addPostav.Show();
        }

        private void Sklad_Activated(object sender, EventArgs e)
        {
            LoadData();
        }

        private void производителиToolStripMenuItem_Click(object sender, EventArgs e)
        {
            SpravManufactures spravManufactures = new SpravManufactures();
            spravManufactures.Show();
        }

        private void поставщикиToolStripMenuItem_Click(object sender, EventArgs e)
        {
            SpravPostav spravPostav = new SpravPostav();
            spravPostav.Show();
        }

        private void препаратыToolStripMenuItem_Click(object sender, EventArgs e)
        {
            SpravPreparat spravPreparat = new SpravPreparat();
            spravPreparat.Show();
        }

        private void видыПрепаратовToolStripMenuItem_Click(object sender, EventArgs e)
        {
            SpravTypePreparat spravTypePreparat = new SpravTypePreparat();
            spravTypePreparat.Show();
        }

        private void button8_Click(object sender, EventArgs e)
        {
            panel1.Visible = false;
        }

        private void dataGridView1_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            textBox2.Text = dataGridView1.Rows[dataGridView1.CurrentCell.RowIndex].Cells[0].Value.ToString();
            textBox3.Text = dataGridView1.Rows[dataGridView1.CurrentCell.RowIndex].Cells[2].Value.ToString();
            textBox4.Text = dataGridView1.Rows[dataGridView1.CurrentCell.RowIndex].Cells[3].Value.ToString();
            textBox5.Text = dataGridView1.Rows[dataGridView1.CurrentCell.RowIndex].Cells[7].Value.ToString();
        }

        private void button7_Click(object sender, EventArgs e)
        {
            var dialogResult = MessageBox.Show("Вы уверены, что хотите списать выбранный препарат?", "Ветклиника", 
                MessageBoxButtons.YesNo, MessageBoxIcon.Question); 

            if (dialogResult == DialogResult.Yes)
            {
                //Добавление записи в историю списаний
                {
                    OleDbCommand cmd = new OleDbCommand("INSERT INTO [История списаний] ([Вид препарата], Название, Производитель, " +
                        $" [Срок годности], [Причина списания], [Дата списания], [Сотрудник]) VALUES " +
                        $"('{dataGridView1.Rows[dataGridView1.CurrentCell.RowIndex].Cells[1].Value.ToString()}', '{textBox3.Text}', " +
                        $"'{textBox4.Text}', '{textBox5.Text}', '{comboBox3.Text}', '{DateTime.Now.ToShortDateString()}', '{sotr}')", connection);

                    connection.Open();
                    cmd.ExecuteNonQuery();
                    connection.Close();


                    //Удаление препарата со склада
                    {
                        OleDbCommand deletePreparatFromSklad = new OleDbCommand($"DELETE FROM [Склад] WHERE Артикул={textBox2.Text}", connection);

                        connection.Open();
                        deletePreparatFromSklad.ExecuteNonQuery();
                        connection.Close();

                        MessageBox.Show("Препарат успешно списан", "Ветклиника");
                        panel1.Visible = false;
                        LoadData();
                    }

                }
            }
        }

        private void button9_Click(object sender, EventArgs e)
        {
            string article = dataGridView1.Rows[dataGridView1.CurrentCell.RowIndex].Cells[0].Value.ToString();

            AddRashodPreparat addRashodPreparat = new AddRashodPreparat();
            addRashodPreparat.Show();

            addRashodPreparat.article = article;
            addRashodPreparat.LoadData();
        }

        private void button2_Click(object sender, EventArgs e)
        {
            panel1.Visible = true;
        }

        private void button4_Click(object sender, EventArgs e)
        {
            HistoryPostav historyPostav = new HistoryPostav();
            historyPostav.Show();
        }

        private void button3_Click(object sender, EventArgs e)
        {
            HistoryOffs historyOffs = new HistoryOffs();
            historyOffs.Show();
        }
    }
}
