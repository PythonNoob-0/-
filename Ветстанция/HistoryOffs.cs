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
    public partial class HistoryOffs : Form
    {
        public HistoryOffs()
        {
            InitializeComponent();
        }

        OleDbConnection connection = new OleDbConnection(ConfigurationManager.ConnectionStrings["vetDB"].ConnectionString);
        public string sotr = "Меджитов Владислав Эльдарович";

        void LoadData()
        {
            connection.Open();
            OleDbCommand command = new OleDbCommand("SELECT * FROM [История списаний]", connection);
            OleDbDataAdapter oDA = new OleDbDataAdapter(command);
            DataTable dt = new DataTable();
            oDA.Fill(dt);
            connection.Close();

            dataGridView1.DataSource = dt;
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

        private void HistoryOffs_Load(object sender, EventArgs e)
        {
            LoadData();
        }
    }
}
