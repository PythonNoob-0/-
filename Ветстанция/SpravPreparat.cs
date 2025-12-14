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
    public partial class SpravPreparat : Form
    {
        public SpravPreparat()
        {
            InitializeComponent();
        }

        OleDbConnection connection = new OleDbConnection(ConfigurationManager.ConnectionStrings["vetDB"].ConnectionString);

        void LoadData()
        {
            //Загрузка препаратов
            {
                connection.Open();
                OleDbCommand command = new OleDbCommand("select * from Препараты", connection);
                OleDbDataAdapter SDA = new OleDbDataAdapter(command);
                DataTable dt = new DataTable();
                SDA.Fill(dt);
                connection.Close();

                dataGridView1.DataSource = dt;
                dataGridView1.Columns[0].Width = 40;
            }

            //Загрузка производителей
            {
                connection.Open();
                OleDbCommand command = new OleDbCommand("select [Полное наименование] from [Производители препаратов]", connection);
                OleDbDataAdapter SDA = new OleDbDataAdapter(command);
                DataTable dt = new DataTable();
                SDA.Fill(dt);
                connection.Close();

                if (dt.Rows.Count > 0)
                {
                    comboBox2.Items.Clear();
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        comboBox2.Items.Add(dt.Rows[i][0].ToString());
                    }
                }
                
            }

            //Загрузка видов препаратов
            {
                connection.Open();
                OleDbCommand command = new OleDbCommand("select [Название] from [Виды препаратов]", connection);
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

        private void label3_Click(object sender, EventArgs e)
        {

        }

        private void SpravPreparat_Load(object sender, EventArgs e)
        {
            LoadData();
        }
    }
}
