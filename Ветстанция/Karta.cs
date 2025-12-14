using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Windows.Forms;
using Word = Microsoft.Office.Interop.Word;



namespace Ветстанция
{
    public partial class Karta : Form
    {
        public Karta()
        {
            InitializeComponent();
        }

        SqlConnection con = new SqlConnection(@"Data Source=(LocalDB)\MSSQLLocalDB;AttachDbFilename=" + @AppDomain.CurrentDomain.BaseDirectory + @"Vet.mdf;Integrated Security=True");

        public string SotrName = "";

        public void ReplaceWordStub(string stubToReplace, string text, Word.Document wordDocument)
        {
            var range = wordDocument.Content;
            range.Find.ClearFormatting();
            range.Find.Execute(FindText: stubToReplace, ReplaceWith: text);
            
        }


        public void LoadData(string name)
        {
            con.Open();
            SqlCommand command = new SqlCommand("select * from [Амбулаторный журнал] where ([Вид, пол, возраст и кличка] like N'%"+name+"')", con);
            SqlDataAdapter SDA = new SqlDataAdapter(command);
            DataTable dt = new DataTable();
            SDA.Fill(dt);
            con.Close();

            dataGridView1.DataSource = dt;
            dataGridView1.Columns[0].Width = 30;
        }

        public void LoadPriv()
        {
            dataGridView2.Rows.Clear();
            con.Open();
            SqlCommand command = new SqlCommand("select * from [История прививок] where [Пациент]='"+label9.Text+"'", con);
            SqlDataAdapter SDA = new SqlDataAdapter(command);
            DataTable dt = new DataTable();
            SDA.Fill(dt);
            con.Close();

            for (int i = 0; i < dt.Rows.Count; i++)
            {
                dataGridView2.Rows.Add();
                for (int y = 0; y < dt.Columns.Count; y++)
                {
                    
                    dataGridView2.Rows[i].Cells[y].Value = dt.Rows[i][y].ToString();
                }
            }

        }

        public void GetInfo(string name)
        {
            con.Open();
            SqlCommand command = new SqlCommand("select  [Владелец], [Телефон], [Вид], [Кличка], [ID] from [Пациенты] where [id] like N'%" + name + "%'", con);
            SqlDataAdapter SDA = new SqlDataAdapter(command);
            DataTable dt = new DataTable();
            SDA.Fill(dt);
            con.Close();

            label5.Text = dt.Rows[0][0].ToString();
            label6.Text = dt.Rows[0][1].ToString();
            label7.Text = dt.Rows[0][2].ToString();
            label8.Text = dt.Rows[0][3].ToString();
            label9.Text = dt.Rows[0][4].ToString();
        }

        private void Karta_Load(object sender, EventArgs e)
        {

        }

        private void button1_Click(object sender, EventArgs e)
        {
            Form4 f4 = new Form4();
            f4.Show();
            f4.LoadInfo(Convert.ToInt32(label9.Text));
            
            
            Form3 f3 = new Form3();
            f3.Close();
            this.Close();
        }

        private void button2_Click(object sender, EventArgs e)
        {
            textBox5.Text = dataGridView1.Rows[dataGridView1.Rows.Count - 1].Cells[0].Value.ToString();
            panel1.Visible = true;
            textBox4.Text = SotrName;

        }

        //TODO: Вынесение исхода

        private void checkBox1_CheckedChanged(object sender, EventArgs e)
        {
            if (checkBox1.Checked)
            {
                textBox2.Text = dataGridView1.Rows[dataGridView1.Rows.Count-1].Cells[4].Value.ToString();
            }
            else
            {
                textBox2.Text = "";
            }
        }

        private void button5_Click(object sender, EventArgs e)
        {
            panel1.Visible = false;
            textBox2.Text = "";
            textBox4.Text = "";
        }

        private void button6_Click(object sender, EventArgs e)
        {
            //Сохранение данных
            int currentRow = dataGridView1.CurrentCell.RowIndex;
            con.Open();
            SqlCommand command = new SqlCommand("update [Амбулаторный журнал] SET [Диагноз заключительный]=@diag, " +
                "[Исход болезни]=@ishod, [Дата вынесения исхода]=@data, [Специалист]=@spec where [ID]='" + textBox5.Text + "'", con);
            command.Parameters.AddWithValue("diag", textBox2.Text);
            command.Parameters.AddWithValue("ishod", comboBox1.Text);
            command.Parameters.AddWithValue("data", dateTimePicker1.Value.ToShortDateString());
            command.Parameters.AddWithValue("spec", textBox4.Text);
            command.ExecuteNonQuery();
            con.Close();

            

            MessageBox.Show("Данные успешно сохранены", "Вынесение исхода болезни");

            if (comboBox1.Text=="Выздоровление")
            {
                Word.Application wdApp = new Word.Application();

                Word.Document wdDoc = wdApp.Documents.Add(AppDomain.CurrentDomain.BaseDirectory + @"Шаблоны\Выписка.docx");

                wdApp.Visible = false;

                ReplaceWordStub("#жив", dataGridView1.Rows[dataGridView1.Rows.Count - 1].Cells[3].Value.ToString(), wdDoc);
                ReplaceWordStub("#фио", label5.Text, wdDoc);
                ReplaceWordStub("#дата_приема", dataGridView1.Rows[dataGridView1.Rows.Count-1].Cells[1].Value.ToString(), wdDoc);
                ReplaceWordStub("#дата_выписки", dateTimePicker1.Value.ToShortDateString(), wdDoc);
                ReplaceWordStub("#врач", SotrName, wdDoc);
                ReplaceWordStub("#диаг", textBox2.Text, wdDoc);

                wdApp.Visible = true;
                wdApp.ActiveDocument.SaveAs(@"C:\Ветстанция\Амбулаторный журнал\Исход болезни №" + dataGridView1.Rows[currentRow].Cells[0].Value.ToString() + ".docx");

            }
            else
            {
                Word.Application wdApp = new Word.Application();

                Word.Document wdDoc = wdApp.Documents.Add(AppDomain.CurrentDomain.BaseDirectory + @"Шаблоны\Смерть животного.docx");

                wdApp.Visible = false;

                ReplaceWordStub("#жив", dataGridView1.Rows[dataGridView1.Rows.Count - 1].Cells[3].Value.ToString(), wdDoc);
                ReplaceWordStub("#фио", label5.Text, wdDoc);
                ReplaceWordStub("#дата", dateTimePicker1.Value.ToShortDateString(), wdDoc);
                ReplaceWordStub("#дата1", dateTimePicker1.Value.ToShortDateString(), wdDoc);
                ReplaceWordStub("#врач", SotrName, wdDoc);
                ReplaceWordStub("#диаг", textBox2.Text, wdDoc);


                con.Open();
                SqlCommand command2 = new SqlCommand("delete from [Пациенты] where [Id]='" + label9.Text + "'", con);
                command2.ExecuteNonQuery();
                con.Close();
                Karta f1 = new Karta();
                f1.Close();


                wdApp.Visible = true;
                wdApp.ActiveDocument.SaveAs(@"C:\Ветстанция\Амбулаторный журнал\Исход болезни №" + dataGridView1.Rows[currentRow].Cells[0].Value.ToString() + ".docx");



            }


            panel2.Visible = false;

            panel1.Visible = false;
            textBox2.Text = "";
            textBox4.Text = "";

            LoadData(label8.Text);
        }

        private void tabPage1_Enter(object sender, EventArgs e)
        {
            
        }

        private void tabPage2_Enter(object sender, EventArgs e)
        {
            LoadPriv();
        }

        private void button7_Click(object sender, EventArgs e)
        {
            con.Open();
            SqlCommand command = new SqlCommand("select [id] from [История прививок] order by [id] DESC", con);
            int id = Convert.ToInt32(command.ExecuteScalar());

            SqlCommand com = new SqlCommand("insert into [История прививок] VALUES (@id, @name, @data, @place, @pac)", con);
            com.Parameters.AddWithValue("id", id.ToString());
            com.Parameters.AddWithValue("name", comboBox2.Text);
            com.Parameters.AddWithValue("data", dateTimePicker2.Value.ToShortDateString());
            com.Parameters.AddWithValue("place", textBox6.Text);
            com.Parameters.AddWithValue("pac", label9.Text);
            com.ExecuteNonQuery();
            con.Close();

            MessageBox.Show("Данные успешно сохранены", "Добавление записи");

            panel2.Visible = false;

            LoadPriv();

            Word.Application wdApp = new Word.Application();

            Word.Document wdDoc = wdApp.Documents.Add(AppDomain.CurrentDomain.BaseDirectory + @"Шаблоны\Справка о прививке.docx");

            wdApp.Visible = false;

            ReplaceWordStub("#прививка", comboBox2.Text, wdDoc);
            ReplaceWordStub("#адрес", textBox6.Text, wdDoc);
            ReplaceWordStub("#фио", label5.Text, wdDoc);
            ReplaceWordStub("#жив", (label7.Text + " " + label8.Text), wdDoc);
            ReplaceWordStub("#заведующий", SotrName, wdDoc);
            ReplaceWordStub("#дата", dateTimePicker2.Value.ToShortDateString(), wdDoc);

            wdApp.Visible = true;
            wdApp.ActiveDocument.SaveAs(@"C:\Ветстанция\Амбулаторный журнал\Справка о прививке.docx");
            



        }

        private void button8_Click(object sender, EventArgs e)
        {
            panel2.Visible = false;
        }

        private void button3_Click(object sender, EventArgs e)
        {
            panel3.Visible = true;
            textBox3.Text = SotrName;
        }

        private void button10_Click(object sender, EventArgs e)
        {
            panel3.Visible = false;
            textBox1.Text = "";
            textBox3.Text = "";

        }

        private void button9_Click(object sender, EventArgs e)
        {
            Word.Application wdApp = new Word.Application();

            Word.Document wdDoc = wdApp.Documents.Add(AppDomain.CurrentDomain.BaseDirectory + @"Шаблоны\Направление.docx");

            wdApp.Visible = false;

            ReplaceWordStub("#адрес", textBox1.Text, wdDoc);
            ReplaceWordStub("#видисследования", comboBox3.Text, wdDoc);
            ReplaceWordStub("#фио", label5.Text, wdDoc);
            ReplaceWordStub("#жив", (label7.Text + " " + label8.Text), wdDoc);
            ReplaceWordStub("#заведующий", textBox3.Text, wdDoc);
            ReplaceWordStub("#дата", dateTimePicker3.Value.ToShortDateString(), wdDoc);

            wdApp.Visible = true;
            wdApp.ActiveDocument.SaveAs(@"C:\Ветстанция\Амбулаторный журнал\Направление.docx");


            panel3.Visible = false;
            
        }

        private void button4_Click(object sender, EventArgs e)
        {
            panel2.Visible = true;
            
        }

        private void button11_Click(object sender, EventArgs e)
        {
           
        }

        private void panel2_VisibleChanged(object sender, EventArgs e)
        {
            List<string> _dt = new List<string>();
            for (int i = 0; i < comboBox4.Items.Count; i++)
            {
                _dt.Add(comboBox4.Items[i].ToString());
            }

            comboBox2.DataSource = _dt;
            comboBox2.AutoCompleteMode = AutoCompleteMode.SuggestAppend;
            comboBox2.AutoCompleteSource = AutoCompleteSource.ListItems;
        }

        private void panel3_VisibleChanged(object sender, EventArgs e)
        {
            List<string> _dt = new List<string>();
            for (int i = 0; i < comboBox4.Items.Count; i++)
            {
                _dt.Add(comboBox4.Items[i].ToString());
            }

            comboBox3.DataSource = _dt;
            comboBox3.AutoCompleteMode = AutoCompleteMode.SuggestAppend;
            comboBox3.AutoCompleteSource = AutoCompleteSource.ListItems;
        }
    }
}
