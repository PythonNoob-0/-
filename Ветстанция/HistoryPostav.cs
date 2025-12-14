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
    public partial class HistoryPostav : Form
    {
        public HistoryPostav()
        {
            InitializeComponent();
        }

        OleDbConnection connection = new OleDbConnection(ConfigurationManager.ConnectionStrings["vetDB"].ConnectionString);
        public string sotr = "Меджитов Владислав Эльдарович";

        void LoadData()
        {
            connection.Open();
            OleDbCommand command = new OleDbCommand("SELECT * FROM [История поставок]", connection);
            OleDbDataAdapter oDA = new OleDbDataAdapter(command);
            DataTable dt = new DataTable();
            oDA.Fill(dt);
            connection.Close();

            dataGridView1.DataSource = dt;
        }

        private void HistoryPostav_Load(object sender, EventArgs e)
        {
            LoadData();
        }

        private void dataGridView1_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            textBox1.Text = dataGridView1.Rows[dataGridView1.CurrentCell.RowIndex].Cells[1].Value.ToString();
            textBox2.Text = dataGridView1.Rows[dataGridView1.CurrentCell.RowIndex].Cells[2].Value.ToString();

            connection.Open();
            OleDbCommand command = new OleDbCommand($"SELECT * FROM [Поставки] WHERE Поставка={dataGridView1.Rows[dataGridView1.CurrentCell.RowIndex].Cells[0].Value.ToString()}", connection);
            OleDbDataAdapter oDA = new OleDbDataAdapter(command);
            DataTable dt = new DataTable();
            oDA.Fill(dt);
            connection.Close();

            dataGridView2.DataSource = dt;

            panel1.Visible = true;
        }

        private void button1_Click(object sender, EventArgs e)
        {
            panel1.Visible = false;
        }

        private void наСкладToolStripMenuItem_Click(object sender, EventArgs e)
        {
            this.Close();

        }

        private void наГлавнуюToolStripMenuItem_Click(object sender, EventArgs e)
        {
            Sklad sklad = new Sklad();
            sklad.Close();
            this.Close();  

            Form1 form = new Form1();
            form.Show();
        }
    }
}
