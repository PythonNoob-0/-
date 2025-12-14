using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Data.SqlClient;
using Excel = Microsoft.Office.Interop.Excel;
using Word = Microsoft.Office.Interop.Word;
using System.Data.OleDb;
using System.Configuration;


namespace Ветстанция
{
    public partial class Journal_A : Form
    {
        public Journal_A()
        {
            InitializeComponent();
        }

        SqlConnection con1 = new SqlConnection(@"Data Source=(LocalDB)\MSSQLLocalDB;AttachDbFilename=" + @AppDomain.CurrentDomain.BaseDirectory + @"Vet.mdf;Integrated Security=True");

        OleDbConnection connection = new OleDbConnection(ConfigurationManager.ConnectionStrings["vetDB"].ConnectionString);

        public string SotrName = "";


        public void ReplaceWordStub(string stubToReplace, string text, Word.Document wordDocument)
        {
            var range = wordDocument.Content;
            range.Find.ClearFormatting();
            range.Find.Execute(FindText: stubToReplace, ReplaceWith: text);

        }

        public void LoadData()
        {
            connection.Open();
            dataGridView1.DataSource = null;
            OleDbCommand command = new OleDbCommand("select * from [Амбулаторный журнал]", connection);
            OleDbDataAdapter SDA = new OleDbDataAdapter(command);
            DataTable dt = new DataTable();
            SDA.Fill(dt);
            connection.Close();

            dataGridView1.DataSource = dt;
            dataGridView1.Columns[0].Width = 30;
        }

        private void Journal_A_Load(object sender, EventArgs e)
        {
            LoadData();

        }

        private void menuStrip1_ItemClicked(object sender, ToolStripItemClickedEventArgs e)
        {

        }

        private void button1_Click(object sender, EventArgs e)
        {
            Form4 f4 = new Form4();
            f4.Show();
            this.Close();
        }

        private void toolStripMenuItem3_Click(object sender, EventArgs e)
        {
            this.Close();
        }

        private void toolStripMenuItem4_Click(object sender, EventArgs e)
        {
            Application.Exit();
        }

        private void button2_Click(object sender, EventArgs e)
        {
            DialogResult result = MessageBox.Show(
                "Вы действительно хотите удалить эту запись?",
                "Сообщение",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Information,
                MessageBoxDefaultButton.Button1,
                MessageBoxOptions.DefaultDesktopOnly);

            //Проверка удаления
            if (result == DialogResult.Yes)
            {
                int currentRow = dataGridView1.CurrentCell.RowIndex;
                int id = Convert.ToInt32(dataGridView1.Rows[currentRow].Cells[0].Value);

                connection.Open();
                OleDbCommand command = new OleDbCommand("delete from [Амбулаторный журнал] where id=" + id.ToString() + "", connection);
                command.ExecuteNonQuery();
                connection.Close();

                LoadData();

            }
            this.Activate();
            Journal_A f1 = new Journal_A();
            f1.Focus();
        }

        int currentRow = 0;
        private void button3_Click(object sender, EventArgs e)
        {
            comboBox3.Text = SotrName;
            currentRow = dataGridView1.CurrentCell.RowIndex;
            textBox5.Text = dataGridView1.Rows[dataGridView1.CurrentCell.RowIndex].Cells[0].Value.ToString();
            panel1.Visible = true;

            //Загрузка диагнозов
            {
                connection.Open();
                OleDbCommand oleDbCommand = new OleDbCommand("SELECT [Название диагноза], [Код МКБ] FROM Диагнозы", connection);
                OleDbDataAdapter adapter = new OleDbDataAdapter(oleDbCommand);
                DataTable dataTable = new DataTable();
                adapter.Fill(dataTable);
                connection.Close();

                if (dataTable.Rows.Count > 0)
                {
                    comboBox2.Items.Clear();
                    for (int i = 0; i < dataTable.Rows.Count; i++)
                    {
                        comboBox2.Items.Add($"{dataTable.Rows[i][0].ToString()} {dataTable.Rows[i][1].ToString()}");
                    }
                }
            }

            //Загрузка списков специалистов
            {
                connection.Open();
                OleDbCommand oleDbCommand = new OleDbCommand("SELECT ФИО FROM Сотрудники WHERE (Должность LIKE '%врач%')", connection);
                OleDbDataAdapter adapter = new OleDbDataAdapter(oleDbCommand);
                DataTable dataTable = new DataTable();
                adapter.Fill(dataTable);
                connection.Close();

                if (dataTable.Rows.Count > 0)
                {
                    comboBox3.Items.Clear();
                    for (int i = 0; i < dataTable.Rows.Count; i++)
                    {
                        comboBox3.Items.Add($"{dataTable.Rows[i][0].ToString()}");
                    }
                }
            }
        }

        private void button5_Click(object sender, EventArgs e)
        {
            panel1.Visible = false;
            comboBox2.Text = "";
            comboBox3.Text = "";
        }

        private void button4_Click(object sender, EventArgs e)
        {
            //Сохранение данных
            connection.Open();
            OleDbCommand command = new OleDbCommand("update [Амбулаторный журнал] SET [Диагноз заключительный]=@diag, " +
                "[Исход болезни]=@ishod, [Дата вынесения исхода]=@data, [Специалист]=@spec where [ID]='" + textBox5.Text + "'", connection);
            command.Parameters.AddWithValue("diag", comboBox2.Text);
            command.Parameters.AddWithValue("ishod", comboBox1.Text);
            command.Parameters.AddWithValue("data", dateTimePicker1.Value.ToShortDateString());
            command.Parameters.AddWithValue("spec", comboBox3.Text);
            command.ExecuteNonQuery();
            connection.Close();

            MessageBox.Show("Данные успешно сохранены", "Вынесение исхода болезни");
            

            LoadData();

            if (comboBox1.Text == "Выздоровление")
            {
                Word.Application wdApp = new Word.Application();

                Word.Document wdDoc = wdApp.Documents.Add(AppDomain.CurrentDomain.BaseDirectory + @"Шаблоны\Выписка.docx");

                wdApp.Visible = false;

                ReplaceWordStub("#жив", dataGridView1.Rows[currentRow].Cells[3].Value.ToString(), wdDoc);
                ReplaceWordStub("#фио", dataGridView1.Rows[currentRow].Cells[2].Value.ToString(), wdDoc);
                ReplaceWordStub("#дата_приема", dataGridView1.Rows[currentRow].Cells[1].Value.ToString(), wdDoc);
                ReplaceWordStub("#дата_выписки", dateTimePicker1.Value.ToShortDateString(), wdDoc);
                ReplaceWordStub("#врач", SotrName, wdDoc);
                ReplaceWordStub("#диаг", comboBox2.Text, wdDoc);

                wdApp.Visible = true;
                wdApp.ActiveDocument.SaveAs(@"C:\Ветстанция\Амбулаторный журнал\Исход болезни №" + dataGridView1.Rows[currentRow].Cells[0].Value.ToString() + ".docx");

            }
            else
            {
                Word.Application wdApp = new Word.Application();

                Word.Document wdDoc = wdApp.Documents.Add(AppDomain.CurrentDomain.BaseDirectory + @"Шаблоны\Смерть животного.docx");

                wdApp.Visible = false;

                ReplaceWordStub("#жив", dataGridView1.Rows[currentRow].Cells[3].Value.ToString(), wdDoc);
                ReplaceWordStub("#фио", dataGridView1.Rows[currentRow].Cells[2].Value.ToString(), wdDoc);
                ReplaceWordStub("#дата", dateTimePicker1.Value.ToShortDateString(), wdDoc);
                ReplaceWordStub("#дата1", dateTimePicker1.Value.ToShortDateString(), wdDoc);
                ReplaceWordStub("#врач", SotrName, wdDoc);
                ReplaceWordStub("#диаг", comboBox2.Text, wdDoc);


                wdApp.Visible = true;
                wdApp.ActiveDocument.SaveAs(@"C:\Ветстанция\Амбулаторный журнал\Исход болезни №" + dataGridView1.Rows[currentRow].Cells[0].Value.ToString() + ".docx");

            }
            
            panel1.Visible = false;
            comboBox2.Text = "";
            comboBox3.Text = "";

        }

        private void checkBox1_CheckedChanged(object sender, EventArgs e)
        {
            if (checkBox1.Checked)
            {
                comboBox2.Text = dataGridView1.Rows[dataGridView1.CurrentCell.RowIndex].Cells[4].Value.ToString();
            }
            else
            {
                comboBox2.Text = "";
            }
        }

        private void dataGridView1_CellContentDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            currentRow = dataGridView1.CurrentCell.RowIndex;
            if (dataGridView1.Rows[currentRow].Cells[7].Value.ToString() == "")
            {

                comboBox3.Text = SotrName;
                textBox5.Text = dataGridView1.Rows[dataGridView1.CurrentCell.RowIndex].Cells[0].Value.ToString();
                panel1.Visible = true;

                //Загрузка диагнозов
                {
                    connection.Open();
                    OleDbCommand oleDbCommand = new OleDbCommand("SELECT [Название диагноза], [Код МКБ] FROM Диагнозы", connection);
                    OleDbDataAdapter adapter = new OleDbDataAdapter(oleDbCommand);
                    DataTable dataTable = new DataTable();
                    adapter.Fill(dataTable);
                    connection.Close();

                    if (dataTable.Rows.Count > 0)
                    {
                        comboBox2.Items.Clear();
                        for (int i = 0; i < dataTable.Rows.Count; i++)
                        {
                            comboBox2.Items.Add($"{dataTable.Rows[i][0].ToString()} {dataTable.Rows[i][1].ToString()}");
                        }
                    }
                }

                //Загрузка списков специалистов
                {
                    connection.Open();
                    OleDbCommand oleDbCommand = new OleDbCommand("SELECT ФИО FROM Сотрудники WHERE (Должность LIKE '%врач%')", connection);
                    OleDbDataAdapter adapter = new OleDbDataAdapter(oleDbCommand);
                    DataTable dataTable = new DataTable();
                    adapter.Fill(dataTable);
                    connection.Close();

                    if (dataTable.Rows.Count > 0)
                    {
                        comboBox3.Items.Clear();
                        for (int i = 0; i < dataTable.Rows.Count; i++)
                        {
                            comboBox3.Items.Add($"{dataTable.Rows[i][0].ToString()}");
                        }
                    }
                }
            }

        }

        private void toolStripMenuItem2_Click(object sender, EventArgs e)
        {
            panel2.Visible = true;
        }

        //TODO: Отчет
        string selectTime = "";
        string vid = "";
        private void radioButton1_CheckedChanged(object sender, EventArgs e)
        {
            if (radioButton1.Checked)
            {
                selectTime = DateTime.Now.ToShortDateString();
            }
            
        }

        private void radioButton2_CheckedChanged(object sender, EventArgs e)
        {
            if (radioButton2.Checked)
            {
                string monate = DateTime.Now.Month.ToString();
                if (monate.Length==1)
                {
                    monate = "0" + monate;
                }
                selectTime = "___" + monate + "%";
            }
        }

        private void radioButton3_CheckedChanged(object sender, EventArgs e)
        {
            if (radioButton3.Checked)
            {
                int lastMonate = DateTime.Now.Month;
                string monate = (lastMonate - 1).ToString();
                if (monate.Length == 1)
                {
                    monate = "0" + monate;
                }
                selectTime = "___" + monate + "%";
            }
        }

        private void radioButton4_CheckedChanged(object sender, EventArgs e)
        {
            if (radioButton4.Checked)
            {
                selectTime = "______" + DateTime.Now.Year.ToString();
            }
        }

        private void radioButton5_CheckedChanged(object sender, EventArgs e)
        {
            if (radioButton5.Checked)
            {
                vid = "([Исход болезни] like N'%р%' or [Исход болезни]=N'')";
            }
        }

        private void radioButton6_CheckedChanged(object sender, EventArgs e)
        {
            if (radioButton6.Checked)
            {
                vid = "([Исход болезни]=N'Выздоровление')";
            }
        }

        private void radioButton7_CheckedChanged(object sender, EventArgs e)
        {
            if (radioButton7.Checked)
            {
                vid = "([Исход болезни]=N'Смерть')";
            }
        }

        private void radioButton8_CheckedChanged(object sender, EventArgs e)
        {
            if (radioButton8.Checked)
            {
                vid = "(([Исход болезни] not like N'%здоров%') and ([Исход болезни]<>N'Смерть'))";
            }
        }

        private void button7_Click(object sender, EventArgs e)
        {
            panel2.Visible = false;
        }

        private void button6_Click(object sender, EventArgs e)
        {
            
            dataGridView2.DataSource = null;
            try
            {
                connection.Open();
                OleDbCommand command = new OleDbCommand($"select * from [Амбулаторный журнал] where ([Дата поступления] like N'{selectTime}') and {vid}", connection);
                OleDbDataAdapter SDa = new OleDbDataAdapter(command);
                DataTable dt = new DataTable();
                SDa.Fill(dt);
                connection.Close();

                dataGridView2.DataSource = dt;

                button9.Enabled = true;
            }
            catch
            {
                MessageBox.Show("Подходящие данные не найдены", "Амбулаторный журнал");
            }

        }

        private void button8_Click(object sender, EventArgs e)
        {
            panel2.Visible = false;
            //previewControl1.Visible = false;
        }

        private void dataGridView1_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            int currentRow = dataGridView1.CurrentCell.RowIndex;
            if (dataGridView1.Rows[currentRow].Cells[7].Value.ToString()=="")
            {
                button3.Enabled = true;
            }
            else
            {
                button3.Enabled = false;

            }

        }

        private void panel2_VisibleChanged(object sender, EventArgs e)
        {
            button9.Enabled = false;
            vid = "([Исход болезни] like N'%р%' or [Исход болезни]=N'')";
            selectTime = DateTime.Now.ToShortDateString();
        }

        private void button9_Click(object sender, EventArgs e)
        {
            //TODO: Вывод в эксель
            //Создание экземпляра приложения
            Excel.Application exApp = new Excel.Application();
            exApp.Visible = false;
            //Создание активной книги и листа
            exApp.Workbooks.Add(@AppDomain.CurrentDomain.BaseDirectory + @"Шаблоны\Амбулаторный отчет.xlsx");
            Excel.Worksheet wSheet = (Excel.Worksheet)exApp.ActiveSheet;
            wSheet.Name = "Амбулаторный отчет";

            //Создание переменных для заполнения
            int number = 1;
            DateTime dateTime = new DateTime();
            dateTime = DateTime.Now;
            //Заполнение данных
            
            var n = 4;
            for (int i = 0; i < dataGridView2.Rows.Count; i++)
            {
                wSheet.Cells[n, 1] = dataGridView2.Rows[i].Cells[0].Value.ToString();
                wSheet.Cells[n, 2] = dataGridView2.Rows[i].Cells[1].Value.ToString();
                wSheet.Cells[n, 3] = dataGridView2.Rows[i].Cells[2].Value.ToString();
                wSheet.Cells[n, 4] = dataGridView2.Rows[i].Cells[3].Value.ToString();
                wSheet.Cells[n, 5] = dataGridView2.Rows[i].Cells[4].Value.ToString();
                wSheet.Cells[n, 6] = dataGridView2.Rows[i].Cells[5].Value.ToString();
                wSheet.Cells[n, 7] = dataGridView2.Rows[i].Cells[6].Value.ToString();
                wSheet.Cells[n, 8] = dataGridView2.Rows[i].Cells[7].Value.ToString();
                wSheet.Cells[n, 9] = dataGridView2.Rows[i].Cells[8].Value.ToString();
                wSheet.Cells[n, 10] = dataGridView2.Rows[i].Cells[9].Value.ToString();
                n++;

            }

            //Задание границ для диапазона ячеек
            Excel.Range range2 = wSheet.get_Range("A4", "J" + (n - 1).ToString());
            range2.Borders.get_Item(Excel.XlBordersIndex.xlEdgeBottom).LineStyle = Excel.XlLineStyle.xlContinuous;
            range2.Borders.get_Item(Excel.XlBordersIndex.xlEdgeRight).LineStyle = Excel.XlLineStyle.xlContinuous;
            range2.Borders.get_Item(Excel.XlBordersIndex.xlInsideHorizontal).LineStyle = Excel.XlLineStyle.xlContinuous;
            range2.Borders.get_Item(Excel.XlBordersIndex.xlInsideVertical).LineStyle = Excel.XlLineStyle.xlContinuous;
            range2.Borders.get_Item(Excel.XlBordersIndex.xlEdgeTop).LineStyle = Excel.XlLineStyle.xlContinuous;

            wSheet.Cells[n + 1, 1] = "Дата составления отчета:";
            wSheet.Cells[n + 1, 2] = DateTime.Now.ToShortDateString();
            wSheet.Cells[n + 2, 1] = "Директор ветеринарной станции";
            wSheet.Cells[n + 2, 2] = "________________";
            wSheet.Cells[n + 2, 3] = "Меджитов Э.Н.";



            //Завершение работы
            exApp.ActiveWorkbook.SaveAs(@"C:\Ветстанция\Амбулаторный журнал\Амбулаторный журнал от " + DateTime.Now.ToShortDateString() + ".xlsx");
            exApp.Visible = true;
            panel2.Visible = false;
        }


        //Фильтры
        public string filtrum = "0";
        private void radioButton10_CheckedChanged(object sender, EventArgs e)
        {
            if (radioButton10.Checked)
            {
                filtrum = "%здоров%";
                connection.Open();
                OleDbCommand command = new OleDbCommand("select * from [Амбулаторный журнал] where [Исход болезни]=N'Выздоровление'", connection);
                OleDbDataAdapter sda1 = new OleDbDataAdapter(command);
                DataTable dt = new DataTable();
                sda1.Fill(dt);
                connection.Close();

                dataGridView1.DataSource = dt;
                dataGridView1.Columns[0].Width = 30;

            }

        }

        private void radioButton11_CheckedChanged(object sender, EventArgs e)
        {
            if (radioButton11.Checked)
            {
                filtrum = "%мерть%";
                connection.Open();
                OleDbCommand command = new OleDbCommand("select * from [Амбулаторный журнал] where [Исход болезни]=N'Смерть'", connection);
                OleDbDataAdapter sda1 = new OleDbDataAdapter(command);
                DataTable dt = new DataTable();
                sda1.Fill(dt);
                connection.Close();


                dataGridView1.DataSource = dt;
                dataGridView1.Columns[0].Width = 30;
            }
        }

        private void radioButton12_CheckedChanged(object sender, EventArgs e)
        {
            if (radioButton12.Checked)
            {
                LoadData();
                filtrum = "-1";
                for (int i = 0; i < dataGridView1.Rows.Count; i++)
                {
                    if (dataGridView1.Rows[i].Cells[7].Value.ToString().Length>3)
                    {
                        dataGridView1.Rows.RemoveAt(i);
                        i = -1;
                    }
                }
            }
        }

        private void textBox1_TextChanged(object sender, EventArgs e)
        {
            if (textBox1.Text.Length > 0)
            {
                if (checkBox3.Checked)
                {
                    string query = textBox1.Text;
                    connection.Open();
                    OleDbCommand command = new OleDbCommand($"select * from [Амбулаторный журнал] where " +
                        $"([Дата поступления] like N'%{query}_%') or " +
                        $"([Хозяйство или владелец] like N'%{query}_%') or " +
                        $"([Вид, пол, возраст и кличка] like N'%{query}_%') or " +
                        $"([Диагноз первоначальный] like N'%{query}_%') or " +
                        $"([Дополнительные исследования, заметки] like N'{query}%') or " +
                        $"([Диагноз заключительный] like N'%{query}_%') or " +
                        $"([Исход болезни] like N'{query}') or " +
                        $"([Дата вынесения исхода] like N'{query}') or " +
                        $"([Специалист] like N'{query}_%')", connection);
                    OleDbDataAdapter SDA = new OleDbDataAdapter(command);
                    DataTable dt = new DataTable();
                    SDA.Fill(dt);
                    connection.Close();

                    dataGridView1.DataSource = dt;
                    dataGridView1.Columns[0].Width = 30;

                }
                else
                {
                    string query = textBox1.Text.ToLower();
                    connection.Open();
                    OleDbCommand command = new OleDbCommand($"select * from [Амбулаторный журнал] where " +
                        $"([Дата поступления] like N'%{query}%') or " +
                        $"([Хозяйство или владелец] like N'%{query}%') or " +
                        $"([Вид, пол, возраст и кличка] like N'%{query}%') or " +
                        $"([Диагноз первоначальный] like N'%{query}%') or " +
                        $"([Дополнительные исследования, заметки] like N'%{query}%') or " +
                        $"([Диагноз заключительный] like N'%{query}%') or " +
                        $"([Исход болезни] like N'%{query}%') or " +
                        $"([Дата вынесения исхода] like N'%{query}%') or " +
                        $"([Специалист] like N'%{query}%')", connection);
                    OleDbDataAdapter SDA = new OleDbDataAdapter(command);
                    DataTable dt = new DataTable();
                    SDA.Fill(dt);
                    connection.Close();

                    dataGridView1.DataSource = dt;
                    dataGridView1.Columns[0].Width = 30;
                }
            }
            else
            {
                LoadData();
            }
        }

        private void radioButton9_CheckedChanged(object sender, EventArgs e)
        {
            if (radioButton9.Checked)
            {

                LoadData();

            }
        }

        private void button10_Click(object sender, EventArgs e)
        {
            
        }

        private void checkBox2_CheckedChanged(object sender, EventArgs e)
        {

        }

        private void сменитьПользователяToolStripMenuItem_Click(object sender, EventArgs e)
        {
            this.Close();
            

            Vhod f2 = new Vhod();
            f2.ShowDialog();

            Form1 f1 = new Form1();
            f1.Hide();
        }
    }
}
