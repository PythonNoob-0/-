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
using Word = Microsoft.Office.Interop.Word;
using Excel = Microsoft.Office.Interop.Excel;
using System.Threading;

namespace Ветстанция
{
    public partial class Journal_Pr : Form
    {
        public Journal_Pr()
        {
            InitializeComponent();
        }

        SqlConnection con = new SqlConnection(@"Data Source=(LocalDB)\MSSQLLocalDB;AttachDbFilename=" + @AppDomain.CurrentDomain.BaseDirectory + @"Vet.mdf;Integrated Security=True");

        int nummer = 1;

        public int NextNumber(string table)
        {
            con.Open();
            int nm = 1;
            try
            {
                SqlCommand command = new SqlCommand($"select [id] from [{table}] order by [id] DESC", con);
                 nm = Convert.ToInt32(command.ExecuteScalar().ToString());
                nm++;
            }
            catch
            {
                nm = 1;
            }
                con.Close();

            return nm;

        }

        //Получение списка испорченных продуктов, либо продуктов с истекающим сроком годности
        public List<int> shelfLifeofRawMaterials(string s, int QorL)
        {
            //Получение данных о продуктах и их сроках годности 
            con.Open();
            SqlCommand command = new SqlCommand(s, con);
            SqlDataAdapter SDA = new SqlDataAdapter(command);
            DataTable date1 = new DataTable();
            //Сохранение данных в виртуальную таблицу date1
            SDA.Fill(date1);
            con.Close();

            //Список испорченных продуктов
            List<int> porch = new List<int>();
            //Срок годности в днях
            int srok = new int();
            //Дата изготовления
            DateTime oldDate = new DateTime();
            //Текущая дата
            DateTime nowDate = new DateTime();
            nowDate = DateTime.Now;
            //Тип данных для проверки разницы дат
            TimeSpan raznizaDate = new TimeSpan();


            for (int i = 0; i < date1.Rows.Count; i++)
            {
                try
                {

                    srok = Convert.ToInt32(date1.Rows[i][2]);
                    oldDate = Convert.ToDateTime(date1.Rows[i][1]);
                    raznizaDate = nowDate.Subtract(oldDate);
                    switch (QorL) //Выборка испорченных продуктов, либо продуктов с истекающим сроком годности
                    {
                        case 1:
                            {
                                if (Convert.ToInt32(raznizaDate.Days) > srok)
                                {
                                    porch.Add(Convert.ToInt32(date1.Rows[i][0]));
                                }
                                break;
                            }
                        case 2:
                            {
                                if (Convert.ToInt32(raznizaDate.Days) > (srok - 30))
                                {
                                    porch.Add(Convert.ToInt32(date1.Rows[i][0]));
                                }
                                break;
                            }
                    }
                }
                catch
                {

                }
            }
            return porch;

        }

        
        //Проверка наличия испорченных продуктов
        public void qualityСhecking(string query, DataGridView dataGridView)
        {
            List<int> array = shelfLifeofRawMaterials(query, 1);
            int porch = new int();
            for (int f = 0; f < array.Count; f++)
            {

                for (int i = 0; i < dataGridView.Rows.Count; i++)
                {
                    porch = int.Parse(dataGridView.Rows[i].Cells[0].Value.ToString());
                    int srok = array[f];
                    if (porch == srok)
                    {
                        dataGridView.Rows[i].DefaultCellStyle.BackColor = Color.Red;
                    }
                }
            }
        }
        //Проверка продуктов с истекающимс сроком годности
        public void checkQualityLimit(string query, DataGridView dataGridView)
        {
            List<int> array = shelfLifeofRawMaterials(query, 2);
            int porch = new int();
            for (int f = 0; f < array.Count; f++)
            {

                for (int i = 0; i < dataGridView.Rows.Count; i++)
                {
                    porch = int.Parse(dataGridView.Rows[i].Cells[0].Value.ToString());
                    int srok = array[f];
                    if (porch == srok)
                    {
                        dataGridView.Rows[i].DefaultCellStyle.BackColor = Color.Yellow;
                    }
                }
            }
        }



        public void ReplaceWordStub(string stubToReplace, string text, Word.Document wordDocument)
        {
            var range = wordDocument.Content;
            range.Find.ClearFormatting();
            range.Find.Execute(FindText: stubToReplace, ReplaceWith: text);
        }

        public void LoadVAC()
        {
            con.Open();
            SqlCommand command = new SqlCommand("select * from [Вакцинации] order by [id] ASC", con);
            SqlDataAdapter SDA = new SqlDataAdapter(command);
            DataTable dt = new DataTable();
            SDA.Fill(dt);
            con.Close();

            dataGridView1.DataSource = dt;
            dataGridView1.Columns[0].Width = 30;

            //qualityСhecking("select [id], [Дата], [Срок годности] from [Вакцинации]", dataGridView1);
            //checkQualityLimit("select [id], [Дата], [Срок годности] from [Вакцинации]", dataGridView1);

        }

        public void LoadDez()
        {
            con.Open();
            SqlCommand command = new SqlCommand("select * from [Дезинфекции] order by [id] ASC", con);
            SqlDataAdapter SDA = new SqlDataAdapter(command);
            DataTable dt = new DataTable();
            SDA.Fill(dt);
            con.Close();

            dataGridView2.DataSource = dt;
            dataGridView2.Columns[0].Width = 30;

            //qualityСhecking("select [id], [Дата], [Срок годности] from [Дезинфекции]", dataGridView2);
            //checkQualityLimit("select [id], [Дата], [Срок годности] from [Дератизации]", dataGridView2);

        }

        public void LoadDeraz()
        {
            con.Open();
            SqlCommand command = new SqlCommand("select * from [Дератизации] order by [id] ASC", con);
            SqlDataAdapter SDA = new SqlDataAdapter(command);
            DataTable dt = new DataTable();
            SDA.Fill(dt);
            con.Close();

            dataGridView3.DataSource = dt;
            dataGridView3.Columns[0].Width = 30;

            //qualityСhecking("select [id], [Дата], [Срок годности] from [Дератизации]", dataGridView3);
            //checkQualityLimit("select [id], [Дата], [Срок годности] from [Дератизации]", dataGridView3);

        }

        private void Journal_Pr_Load(object sender, EventArgs e)
        {
            LoadVAC();
            tabControl1.SelectedTab = tabPage1;

        }

        private void tabControl1_Selecting(object sender, TabControlCancelEventArgs e)
        {
            LoadDeraz();
            LoadDez();
            LoadVAC();


            checkQualityLimit("select [id], [Дата], [Срок годности] from [Вакцинации]", dataGridView1);
            checkQualityLimit("select [id], [Дата], [Срок годности] from [Дезинфекции]", dataGridView2);
            checkQualityLimit("select [id], [Дата], [Срок годности] from [Дератизации]", dataGridView3);

            qualityСhecking("select [id], [Дата], [Срок годности] from [Вакцинации]", dataGridView1);
            qualityСhecking("select [id], [Дата], [Срок годности] from [Дезинфекции]", dataGridView2);
            qualityСhecking("select [id], [Дата], [Срок годности] from [Дератизации]", dataGridView3);

        }

        /// <summary>
        /// Вакцинации
        /// </summary>
        /// <param name="sender"></param>
        /// <param name="e"></param>

        private void tabPage1_Click(object sender, EventArgs e)
        {
            // LoadVAC();
        }


        private void checkBox1_CheckedChanged(object sender, EventArgs e)
        {
            if (checkBox1.Checked)
            {
                groupBox1.Visible = true;
                if (checkBox2.Checked)
                {
                    dataGridView1.Location = new Point(6, 220);
                    dataGridView1.Width = 1370;
                    dataGridView1.Height = 323;
                }
                else
                {
                    dataGridView1.Location = new Point(6, 126);
                    dataGridView1.Width = 1370;
                    dataGridView1.Height = 417;
                }

            }
            else
            {
                groupBox1.Visible = false;
                if (checkBox2.Checked)
                {
                    dataGridView1.Location = new Point(6, 220);
                    dataGridView1.Width = 1370;
                    dataGridView1.Height = 323;
                }
                else
                {
                    dataGridView1.Location = new Point(6, 41);
                    dataGridView1.Width = 1370;
                    dataGridView1.Height = 417;
                }
            }
        }

        private void checkBox2_CheckedChanged(object sender, EventArgs e)
        {
            if (checkBox2.Checked)
            {
                dataGridView1.Location = new Point(6, 220);
                groupBox2.Visible = true;
                dataGridView1.Width = 1370;
                dataGridView1.Height = 323;


            }
            else
            {
                groupBox2.Visible = false;
                if (checkBox1.Checked)
                {
                    dataGridView1.Location = new Point(6, 126);
                    dataGridView1.Width = 1370;
                    dataGridView1.Height = 417;
                }
                else
                {
                    dataGridView1.Location = new Point(6, 41);
                    dataGridView1.Width = 1370;
                    dataGridView1.Height = 502;
                }
            }
        }

        private void label2_Click(object sender, EventArgs e)
        {

        }


        private void button1_Click(object sender, EventArgs e)
        {
           
            textBox4.Text = DateTime.Now.ToShortDateString();
            List<string> _dt = new List<string>();
            for (int i = 0; i < comboBox5.Items.Count; i++)
            {
                _dt.Add(comboBox5.Items[i].ToString());
            }
            comboBox1.DataSource = _dt;
            comboBox1.AutoCompleteMode = AutoCompleteMode.SuggestAppend;
            comboBox1.AutoCompleteSource = AutoCompleteSource.ListItems;
            panel1.Visible = true;
        }

        private void button16_Click(object sender, EventArgs e)
        {
            panel1.Visible = false;
            textBox4.Text = "";
            textBox6.Text = "";
            textBox8.Text = "";
            textBox9.Text = "";
            textBox10.Text = "";
            textBox11.Text = "";
            textBox12.Text = "";
            textBox13.Text = "";
            textBox14.Text = "";
            comboBox1.Text = "";
            comboBox2.Text = "";
            comboBox3.Text = "";

        }

        private void button17_Click(object sender, EventArgs e)
        {
            //Сохранение данных

            nummer = NextNumber("Вакцинации");
            con.Open();
            SqlCommand command = new SqlCommand("insert into [Вакцинации] VALUES ("+nummer.ToString()+", @1, @2, @3, @4, @5, @6, @7, @8, @9, @10, @11, @12)", con);
            command.Parameters.AddWithValue("1", textBox4.Text);
            command.Parameters.AddWithValue("2", comboBox1.Text);
            command.Parameters.AddWithValue("3", textBox6.Text);
            command.Parameters.AddWithValue("4", textBox8.Text);
            command.Parameters.AddWithValue("5", textBox9.Text);
            command.Parameters.AddWithValue("6", comboBox2.Text);
            command.Parameters.AddWithValue("7", comboBox3.Text);
            command.Parameters.AddWithValue("8", textBox14.Text);
            command.Parameters.AddWithValue("9", textBox13.Text);
            command.Parameters.AddWithValue("10", textBox12.Text);
            command.Parameters.AddWithValue("11", textBox11.Text);
            command.Parameters.AddWithValue("12", textBox10.Text);
            command.ExecuteNonQuery();
            con.Close();


            MessageBox.Show("Данные успешно добавлены!", "Составление акта о проведении вакцинации");

            //Печать
            var wordApp = new Word.Application();
            wordApp.Visible = false;
            string templatePathObj = @AppDomain.CurrentDomain.BaseDirectory + @"Шаблоны\Вакцинация.docx";
            var wdDoc = wordApp.Documents.Add(templatePathObj);

            ReplaceWordStub("#дата", textBox4.Text, wdDoc);
            ReplaceWordStub("#против", comboBox3.Text, wdDoc);
            ReplaceWordStub("#врач", textBox6.Text, wdDoc);
            ReplaceWordStub("#нач", textBox9.Text, wdDoc);
            ReplaceWordStub("#виджив", comboBox2.Text, wdDoc);
            ReplaceWordStub("#число", textBox11.Text, wdDoc);
            ReplaceWordStub("#хозяйство", comboBox1.Text, wdDoc);
            ReplaceWordStub("#иммунизация", textBox14.Text, wdDoc);
            ReplaceWordStub("#способ", textBox12.Text, wdDoc);
            ReplaceWordStub("#доза", textBox13.Text, wdDoc);
            ReplaceWordStub("#колво", textBox11.Text, wdDoc);
            ReplaceWordStub("#срок", textBox10.Text, wdDoc);

            ReplaceWordStub("#стврач1", textBox8.Text, wdDoc);
            ReplaceWordStub("#нач1", textBox9.Text, wdDoc);
            ReplaceWordStub("#врач1", textBox6.Text, wdDoc);

            wordApp.ActiveDocument.SaveAs(@"C:\Ветстанция\Противоэпизоотический журнал\Акт о вакцинации от " + DateTime.Now.ToShortDateString() + ".docx");

            wordApp.Visible = true;
            wordApp.Activate();
            //Очистка формы
            button16_Click(sender, e);

            LoadVAC();


        }


        /// <summary>
        /// Дезинфекции
        /// </summary>
        /// <param name="sender"></param>
        /// <param name="e"></param>
        /// 
        private void tabPage2_Click(object sender, EventArgs e)
        {
            // LoadDez();
        }
        private void checkBox4_CheckedChanged(object sender, EventArgs e)
        {
            if (checkBox4.Checked)
            {
                groupBox6.Visible = true;
                if (checkBox3.Checked)
                {
                    dataGridView2.Location = new Point(6, 220);
                    dataGridView2.Width = 1370;
                    dataGridView2.Height = 323;
                }
                else
                {
                    dataGridView2.Location = new Point(6, 126);
                    dataGridView2.Width = 1370;
                    dataGridView2.Height = 417;
                }

            }
            else
            {
                groupBox6.Visible = false;
                if (checkBox3.Checked)
                {
                    dataGridView2.Location = new Point(6, 220);
                    dataGridView2.Width = 1370;
                    dataGridView2.Height = 323;
                }
                else
                {
                    dataGridView2.Location = new Point(6, 41);
                    dataGridView2.Width = 1370;
                    dataGridView2.Height = 417;
                }
            }
        }

        private void checkBox3_CheckedChanged(object sender, EventArgs e)
        {
            if (checkBox3.Checked)
            {
                dataGridView2.Location = new Point(6, 220);
                groupBox4.Visible = true;
                dataGridView2.Width = 1370;
                dataGridView2.Height = 323;


            }
            else
            {
                groupBox4.Visible = false;
                if (checkBox4.Checked)
                {
                    dataGridView2.Location = new Point(6, 126);
                    dataGridView2.Width = 1370;
                    dataGridView2.Height = 417;
                }
                else
                {
                    dataGridView2.Location = new Point(6, 41);
                    dataGridView2.Width = 1370;
                    dataGridView2.Height = 502;
                }
            }
        }

        //Отменить
        private void button19_Click(object sender, EventArgs e)
        {
            t1.Text = "";
            t2.Text = "";
            t3.Text = "";
            t4.Text = "";
            t5.Text = "";
            t6.Text = "";
            t7.Text = "";
            t8.Text = "";
            t9.Text = "";
            t10.Text = "";
            t11.Text = "";
            t12.Text = "";
            comboBox6.Text = "";
            panel2.Visible = false;

        }
        //Добавить запись
        private void button8_Click(object sender, EventArgs e)
        {
            panel2.Visible = true;
            List<string> _dt = new List<string>();
            for (int i = 0; i < comboBox5.Items.Count; i++)
            {
                _dt.Add(comboBox5.Items[i].ToString());
            }
            comboBox6.DataSource = _dt;
            comboBox6.AutoCompleteMode = AutoCompleteMode.SuggestAppend;
            comboBox6.AutoCompleteSource = AutoCompleteSource.ListItems;
            t2.Text = DateTime.Now.ToShortDateString();
        }
        //Сохранить
        private void button18_Click(object sender, EventArgs e)
        {
            double rashod = Convert.ToDouble(t11.Text);
            double ploshad = Convert.ToDouble(t7.Text);
            double itogo = rashod * ploshad;

            nummer = NextNumber("Дезинфекции");
            t12.Text = Math.Round(itogo, 2).ToString();
            con.Open();
            SqlCommand command = new SqlCommand("insert into [Дезинфекции] VALUES ("+nummer.ToString()+", @1, @2, @3, @4, @5, @6, @7, @8, @9, @10, @11, @12, @13)", con);
            command.Parameters.AddWithValue("1", t2.Text);
            command.Parameters.AddWithValue("2", comboBox6.Text);
            command.Parameters.AddWithValue("3", t1.Text);
            command.Parameters.AddWithValue("4", t3.Text);
            command.Parameters.AddWithValue("5", t4.Text);
            command.Parameters.AddWithValue("6", t6.Text);
            command.Parameters.AddWithValue("7", t7.Text);
            command.Parameters.AddWithValue("8", t8.Text);
            command.Parameters.AddWithValue("9", t9.Text);
            command.Parameters.AddWithValue("10", t10.Text);
            command.Parameters.AddWithValue("11", t11.Text);
            command.Parameters.AddWithValue("12", t12.Text);
            command.Parameters.AddWithValue("13", t5.Text);
            command.ExecuteNonQuery();
            con.Close();

            MessageBox.Show("Данные успешно сохранены!", "Составление акта о проведении дезинфекции");

            LoadDez();
            

            //Печать
            var wordApp = new Word.Application();
            wordApp.Visible = false;
            string templatePathObj = @AppDomain.CurrentDomain.BaseDirectory + @"Шаблоны\Дезинфекция.docx";
            var wdDoc = wordApp.Documents.Add(templatePathObj);

            ReplaceWordStub("#дата", t2.Text, wdDoc);
            ReplaceWordStub("#против", textBox5.Text, wdDoc);
            ReplaceWordStub("#врач", t1.Text, wdDoc);
            ReplaceWordStub("#нач", t4.Text, wdDoc);
            ReplaceWordStub("#помещение", t6.Text, wdDoc);
            ReplaceWordStub("#площадь", t7.Text, wdDoc);
            ReplaceWordStub("#препарат", t8.Text, wdDoc);
            ReplaceWordStub("#конц", t9.Text, wdDoc);
            ReplaceWordStub("#метод", t10.Text, wdDoc);
            ReplaceWordStub("#расход", t11.Text, wdDoc);
            ReplaceWordStub("#всего", t12.Text, wdDoc);
            ReplaceWordStub("#срок", t5.Text, wdDoc);

            ReplaceWordStub("#стврач1", t3.Text, wdDoc);
            ReplaceWordStub("#нач1", t4.Text, wdDoc);
            ReplaceWordStub("#врач1", t1.Text, wdDoc);

            wordApp.ActiveDocument.SaveAs(@"C:\Ветстанция\Противоэпизоотический журнал\Акт о дезинфекции от " + DateTime.Now.ToShortDateString() + ".docx");

            wordApp.Visible = true;
            wordApp.Activate();

            button19_Click(sender, e);
        }


        /// <summary>
        /// Дератизации
        /// </summary>
        /// <param name="sender"></param>
        /// <param name="e"></param>
        private void checkBox6_CheckedChanged(object sender, EventArgs e)
        {
            if (checkBox6.Checked)
            {
                groupBox9.Visible = true;
                if (checkBox5.Checked)
                {
                    dataGridView3.Location = new Point(6, 220);
                    dataGridView3.Width = 1370;
                    dataGridView3.Height = 323;
                }
                else
                {
                    dataGridView3.Location = new Point(6, 126);
                    dataGridView3.Width = 1370;
                    dataGridView3.Height = 417;
                }

            }
            else
            {
                groupBox9.Visible = false;
                if (checkBox5.Checked)
                {
                    dataGridView3.Location = new Point(6, 220);
                    dataGridView3.Width = 1370;
                    dataGridView3.Height = 323;
                }
                else
                {
                    dataGridView3.Location = new Point(6, 41);
                    dataGridView3.Width = 1370;
                    dataGridView3.Height = 417;
                }
            }
        }

        private void checkBox5_CheckedChanged(object sender, EventArgs e)
        {
            if (checkBox5.Checked)
            {
                dataGridView3.Location = new Point(6, 220);
                groupBox7.Visible = true;
                dataGridView3.Width = 1370;
                dataGridView3.Height = 323;


            }
            else
            {
                groupBox7.Visible = false;
                if (checkBox6.Checked)
                {
                    dataGridView3.Location = new Point(6, 126);
                    dataGridView3.Width = 1370;
                    dataGridView3.Height = 417;
                }
                else
                {
                    dataGridView3.Location = new Point(6, 41);
                    dataGridView3.Width = 1370;
                    dataGridView3.Height = 502;
                }
            }
        }

        private void tabPage3_Click(object sender, EventArgs e)
        {
            //LoadDeraz();
        }

        private void button20_Click(object sender, EventArgs e)
        {
            double rashod = Convert.ToDouble(tx11.Text);
            double ploshad = Convert.ToDouble(tx7.Text);
            double itogo = rashod * ploshad;

            nummer = NextNumber("Дератизации");
            t12.Text = Math.Round(itogo, 2).ToString();
            con.Open();
            SqlCommand command = new SqlCommand("insert into [Дератизации] VALUES (" + nummer.ToString() + ", @1, @2, @3, @4, @5, @6, @7, @8, @9, @10, @11, @12, @13)", con);
            command.Parameters.AddWithValue("1", tx1.Text);
            command.Parameters.AddWithValue("2", comboBox4.Text);
            command.Parameters.AddWithValue("3", tx2.Text);
            command.Parameters.AddWithValue("4", tx3.Text);
            command.Parameters.AddWithValue("5", tx4.Text);
            command.Parameters.AddWithValue("6", tx6.Text);
            command.Parameters.AddWithValue("7", tx7.Text);
            command.Parameters.AddWithValue("8", tx8.Text);
            command.Parameters.AddWithValue("9", tx9.Text);
            command.Parameters.AddWithValue("10", tx10.Text);
            command.Parameters.AddWithValue("11", tx11.Text);
            command.Parameters.AddWithValue("12", tx12.Text);
            command.Parameters.AddWithValue("13", tx5.Text);
            command.ExecuteNonQuery();
            con.Close();

            MessageBox.Show("Данные успешно сохранены!", "Составление акта о проведении дератизации");

            LoadDeraz();

            

            //Печать
            var wordApp = new Word.Application();
            wordApp.Visible = false;
            string templatePathObj = @AppDomain.CurrentDomain.BaseDirectory + @"Шаблоны\Дератизация.docx";
            var wdDoc = wordApp.Documents.Add(templatePathObj);

            ReplaceWordStub("#дата", tx1.Text, wdDoc);
            ReplaceWordStub("#против", textBox7.Text, wdDoc);
            ReplaceWordStub("#врач", tx2.Text, wdDoc);
            ReplaceWordStub("#нач", tx4.Text, wdDoc);
            ReplaceWordStub("#помещение", tx6.Text, wdDoc);
            ReplaceWordStub("#площадь", tx7.Text, wdDoc);
            ReplaceWordStub("#препарат", tx8.Text, wdDoc);
            ReplaceWordStub("#конц", tx9.Text, wdDoc);
            ReplaceWordStub("#метод", tx10.Text, wdDoc);
            ReplaceWordStub("#расход", tx11.Text, wdDoc);
            ReplaceWordStub("#всего", tx12.Text, wdDoc);
            ReplaceWordStub("#срок", tx5.Text, wdDoc);

            ReplaceWordStub("#стврач1", tx3.Text, wdDoc);
            ReplaceWordStub("#нач1", tx4.Text, wdDoc);
            ReplaceWordStub("#врач1", tx1.Text, wdDoc);

            wordApp.ActiveDocument.SaveAs(@"C:\Ветстанция\Противоэпизоотический журнал\Акт о дератизации от " + DateTime.Now.ToShortDateString() + ".docx");

            wordApp.Visible = true;
            wordApp.Activate();

            button21_Click(sender, e);

        }

        private void button21_Click(object sender, EventArgs e)
        {
            tx1.Text = "";
            tx1.Text = "";
            tx1.Text = "";
            tx1.Text = "";
            tx1.Text = "";
            tx1.Text = "";
            tx1.Text = "";
            tx1.Text = "";
            tx1.Text = "";
            tx1.Text = "";
            tx1.Text = "";
            tx1.Text = "";
            comboBox4.Text = "";
            panel3.Visible = false;
        }

        private void toolStripMenuItem3_Click(object sender, EventArgs e)
        {
            Form1 f1 = new Form1();
            f1.Focus();
            this.Close();

        }

        private void toolStripMenuItem4_Click(object sender, EventArgs e)
        {
            Application.Exit();
        }

        private void button13_Click(object sender, EventArgs e)
        {
            panel3.Visible = true;
            List<string> _dt = new List<string>();
            for (int i = 0; i < comboBox5.Items.Count; i++)
            {
                _dt.Add(comboBox5.Items[i].ToString());
            }
            comboBox4.DataSource = _dt;
            comboBox4.AutoCompleteMode = AutoCompleteMode.SuggestAppend;
            comboBox4.AutoCompleteSource = AutoCompleteSource.ListItems;
            tx1.Text = DateTime.Now.ToShortDateString();

        }

        private void tx7_KeyPress(object sender, KeyPressEventArgs e)
        {
            char ch = e.KeyChar;

            if (!Char.IsDigit(ch) && ch != 8) //Если символ, введенный с клавы - не цифра (IsDigit),
            {
                e.Handled = true;// то событие не обрабатывается. ch!=8 (8 - это Backspace)
            }
        }

        private void tx9_TextChanged(object sender, EventArgs e)
        {
            
        }

        private void tx11_TextChanged(object sender, EventArgs e)
        {
            
        }

        private void tx9_KeyPress(object sender, KeyPressEventArgs e)
        {
            char ch = e.KeyChar;

            if (!Char.IsDigit(ch) && ch != 8) //Если символ, введенный с клавы - не цифра (IsDigit),
            {
                e.Handled = true;// то событие не обрабатывается. ch!=8 (8 - это Backspace)
            }
        }

        private void tx11_KeyPress(object sender, KeyPressEventArgs e)
        {
            char ch = e.KeyChar;

            if (!Char.IsDigit(ch) && ch != 8) //Если символ, введенный с клавы - не цифра (IsDigit),
            {
                e.Handled = true;// то событие не обрабатывается. ch!=8 (8 - это Backspace)
            }
        }

        private void t7_KeyPress(object sender, KeyPressEventArgs e)
        {
            char ch = e.KeyChar;

            if (!Char.IsDigit(ch) && ch != 8) //Если символ, введенный с клавы - не цифра (IsDigit),
            {
                e.Handled = true;// то событие не обрабатывается. ch!=8 (8 - это Backspace)
            }
        }

        private void t9_KeyPress(object sender, KeyPressEventArgs e)
        {
            char ch = e.KeyChar;

            if (!Char.IsDigit(ch) && ch != 8) //Если символ, введенный с клавы - не цифра (IsDigit),
            {
                e.Handled = true;// то событие не обрабатывается. ch!=8 (8 - это Backspace)
            }
        }

        private void t11_KeyPress(object sender, KeyPressEventArgs e)
        {
            char ch = e.KeyChar;

            if (!Char.IsDigit(ch) && ch != 8) //Если символ, введенный с клавы - не цифра (IsDigit),
            {
                e.Handled = true;// то событие не обрабатывается. ch!=8 (8 - это Backspace)
            }
        }

        private void t5_KeyPress(object sender, KeyPressEventArgs e)
        {
            char ch = e.KeyChar;

            if (!Char.IsDigit(ch) && ch != 8) //Если символ, введенный с клавы - не цифра (IsDigit),
            {
                e.Handled = true;// то событие не обрабатывается. ch!=8 (8 - это Backspace)
            }
        }

        private void tx5_KeyPress(object sender, KeyPressEventArgs e)
        {
            char ch = e.KeyChar;

            if (!Char.IsDigit(ch) && ch != 8) //Если символ, введенный с клавы - не цифра (IsDigit),
            {
                e.Handled = true;// то событие не обрабатывается. ch!=8 (8 - это Backspace)
            }
        }

        private void textBox10_KeyPress(object sender, KeyPressEventArgs e)
        {
            char ch = e.KeyChar;

            if (!Char.IsDigit(ch) && ch != 8) //Если символ, введенный с клавы - не цифра (IsDigit),
            {
                e.Handled = true;// то событие не обрабатывается. ch!=8 (8 - это Backspace)
            }
        }

        private void textBox11_KeyPress(object sender, KeyPressEventArgs e)
        {
            char ch = e.KeyChar;

            if (!Char.IsDigit(ch) && ch != 8) //Если символ, введенный с клавы - не цифра (IsDigit),
            {
                e.Handled = true;// то событие не обрабатывается. ch!=8 (8 - это Backspace)
            }
        }

        private void textBox13_KeyPress(object sender, KeyPressEventArgs e)
        {
            char ch = e.KeyChar;

            if (!Char.IsDigit(ch) && ch != 8 ) //Если символ, введенный с клавы - не цифра (IsDigit),
            {
                e.Handled = true;// то событие не обрабатывается. ch!=8 (8 - это Backspace)
            }
        }

        private void сменитьПользователяToolStripMenuItem_Click(object sender, EventArgs e)
        {
            this.Close();


            Vhod f2 = new Vhod();
            f2.ShowDialog();

            Form1 f1 = new Form1();
            f1.Hide();
        }

        private void panel2_Paint(object sender, PaintEventArgs e)
        {

        }

        private void textBox1_TextChanged(object sender, EventArgs e)
        {
            con.Open();
            SqlCommand command = new SqlCommand("select * from [Вакцинации] where " +
                "[id] like N'%" + textBox1.Text + "%' or " +
                "[Дата] like N'%" + textBox1.Text + "%' or" +
                "[Хозяйство] like N'%" + textBox1.Text + "%' or" +
                "[Ст врач] like N'%" + textBox1.Text + "%' or" +
                "[Врач] like N'%" + textBox1.Text + "%' or" +
                "[Нач участка] like N'%" + textBox1.Text + "%' or" +
                "[Животные] like N'%" + textBox1.Text + "%' or" +
                "[Против заболевания] like N'%" + textBox1.Text + "%' or" +
                "[Препарат] like N'%" + textBox1.Text + "%' or" +
                "[Способ ввода] like N'%" + textBox1.Text + "%' or" +
                "[Срок годности] like N'%" + textBox1.Text + "%'", con);
            SqlDataAdapter sda = new SqlDataAdapter(command);
            DataTable dt = new DataTable();
            sda.Fill(dt);
            con.Close();

            dataGridView1.DataSource = dt;

            checkQualityLimit("select [id], [Дата], [Срок годности] from [Вакцинации]", dataGridView1);
            qualityСhecking("select [id], [Дата], [Срок годности] from [Вакцинации]", dataGridView1);
        }

        private void textBox2_TextChanged(object sender, EventArgs e)
        {
            con.Open();
            SqlCommand command = new SqlCommand("select * from [Дератизации] where " +
                "[id] like N'%" + textBox2.Text + "%' or " +
                "[Дата] like N'%" + textBox2.Text + "%' or" +
                "[Хозяйство] like N'%" + textBox2.Text + "%' or" +
                "[Ст врач] like N'%" + textBox2.Text + "%' or" +
                "[Врач] like N'%" + textBox2.Text + "%' or" +
                "[Нач участка] like N'%" + textBox2.Text + "%' or" +
                "[Помещения] like N'%" + textBox2.Text + "%' or" +
                "[Площадь] like N'%" + textBox2.Text + "%' or" +
                "[Препарат] like N'%" + textBox2.Text + "%' or" +
                "[Способ ввода] like N'%" + textBox2.Text + "%' or" +
                "[Срок годности] like N'%" + textBox2.Text + "%'", con);
            SqlDataAdapter sda = new SqlDataAdapter(command);
            DataTable dt = new DataTable();
            sda.Fill(dt);
            con.Close();

            dataGridView2.DataSource = dt;

            checkQualityLimit("select [id], [Дата], [Срок годности] from [Дезинфекции]", dataGridView2);
            qualityСhecking("select [id], [Дата], [Срок годности] from [Дезинфекции]", dataGridView2);
        }

        private void textBox3_TextChanged(object sender, EventArgs e)
        {
            con.Open();
            SqlCommand command = new SqlCommand("select * from [Дератизации] where " +
                "[id] like N'%" + textBox3.Text + "%' or " +
                "[Дата] like N'%" + textBox3.Text + "%' or" +
                "[Хозяйство] like N'%" + textBox3.Text + "%' or" +
                "[Ст врач] like N'%" + textBox3.Text + "%' or" +
                "[Врач] like N'%" + textBox3.Text + "%' or" +
                "[Нач участка] like N'%" + textBox3.Text + "%' or" +
                "[Помещения] like N'%" + textBox3.Text + "%' or" +
                "[Площадь] like N'%" + textBox3.Text + "%' or" +
                "[Препарат] like N'%" + textBox3.Text + "%' or" +
                "[Способ ввода] like N'%" + textBox3.Text + "%' or" +
                "[Срок годности] like N'%" + textBox3.Text + "%'", con);
            SqlDataAdapter sda = new SqlDataAdapter(command);
            DataTable dt = new DataTable();
            sda.Fill(dt);
            con.Close();

            dataGridView3.DataSource = dt;

            checkQualityLimit("select [id], [Дата], [Срок годности] from [Дератизации]", dataGridView3);
            qualityСhecking("select [id], [Дата], [Срок годности] from [Дератизации]", dataGridView3);
        }

        private void tabPage1_Enter(object sender, EventArgs e)
        {

            checkQualityLimit("select [id], [Дата], [Срок годности] from [Вакцинации]", dataGridView1);
            qualityСhecking("select [id], [Дата], [Срок годности] from [Вакцинации]", dataGridView1);
        }

        private void tabPage2_Enter(object sender, EventArgs e)
        {

        }

        private void button4_Click(object sender, EventArgs e)
        {
            panel4.Visible = true;
            
            int step = 1;
            int Procent = 1;

            //TODO: Вывод в эксель
            //Создание экземпляра приложения
            Excel.Application exApp = new Excel.Application();
            exApp.Visible = false;
            //Создание активной книги и листа
            exApp.Workbooks.Add(@AppDomain.CurrentDomain.BaseDirectory + @"Шаблоны\Отчет вакцинации.xlsx");
            Excel.Worksheet wSheet = (Excel.Worksheet)exApp.ActiveSheet;
            wSheet.Name = "Вакцинации";

            con.Open();

            //Создание переменных для заполнения
            int number = 1;
            DateTime dateTime = new DateTime();
            dateTime = DateTime.Now;
            //Заполнение данных
            string Hoz = "";
            int Kolvo = 0;
            int monther = 0;
            int row = 2;
            for (int column = 3; column < 14; column++)
            {
                
                row = 2;
                monther++;
                string month = monther.ToString();
                if (month.Length==1)
                {
                    month = "0" + month;
                }
                for (int i = 0; i < 39; i++)
                {
                    step++;
                    if (step>5)
                    {
                        Procent++;
                        label54.Text = Procent.ToString() +"%";
                        step = 1;
                    }
                    try
                    {
                        progressBar1.Value++;
                    }
                    catch
                    {

                    }
                    row++;
                    Kolvo = 0;
                    Hoz = comboBox5.Items[i].ToString();
                    SqlCommand command = new SqlCommand("select [Всего голов] from [Вакцинации] where [Хозяйство] like N'%"+ Hoz +"%' and " +
                        "[Дата] like N'___" + month + "%'", con);
                    SqlDataAdapter sda = new SqlDataAdapter(command);
                    DataTable table = new DataTable();
                    sda.Fill(table);

                    for (int x = 0; x <table.Rows.Count; x++)
                    {
                        Kolvo += Convert.ToInt32(table.Rows[x][0].ToString());
                        
                    }
                    wSheet.Cells[row, column] = Kolvo.ToString();
                }
            }
            con.Close();
            progressBar1.Value = progressBar1.Maximum;
            label54.Text = "100%";
            Thread.Sleep(100);
            panel4.Visible = false;
            wSheet.Cells[46, 2] = "Дата составления отчета: " + dateTime.ToShortDateString();
            wSheet.Cells[47, 2] = "Директор ветеринарной станции ______________";
            wSheet.Cells[47, 3] = "Меджитов Э.Н.";




            exApp.ActiveWorkbook.SaveAs(@"C:\Ветстанция\Противоэпизоотический журнал\Отчет по вакцинациям от " + dateTime.ToShortDateString() + ".xlsx");
            //Завершение работы
            exApp.Visible = true;
            panel2.Visible = false;
        }

        private void panel4_VisibleChanged(object sender, EventArgs e)
        {
            progressBar1.Minimum = 0;
            progressBar1.Maximum = 429;
            progressBar1.Value = 0;
            label54.Text = "1%";
        }

        private void button10_Click(object sender, EventArgs e)
        {
            panel5.Visible = true;

            int step = 1;
            int Procent = 1;

            //TODO: Вывод в эксель
            //Создание экземпляра приложения
            Excel.Application exApp = new Excel.Application();
            exApp.Visible = false;
            //Создание активной книги и листа
            exApp.Workbooks.Add(@AppDomain.CurrentDomain.BaseDirectory + @"Шаблоны\Отчет дезинфекции.xlsx");
            Excel.Worksheet wSheet = (Excel.Worksheet)exApp.ActiveSheet;
            wSheet.Name = "Дезинфекции";

            con.Open();

            //Создание переменных для заполнения
            int number = 1;
            DateTime dateTime = new DateTime();
            dateTime = DateTime.Now;
            //Заполнение данных
            string Hoz = "";
            int Kolvo = 0;
            int monther = 0;
            int row = 2;
            for (int column = 3; column < 14; column++)
            {

                row = 2;
                monther++;
                string month = monther.ToString();
                if (month.Length == 1)
                {
                    month = "0" + month;
                }
                for (int i = 0; i < 39; i++)
                {
                    step++;
                    if (step > 5)
                    {
                        Procent++;
                        label55.Text = Procent.ToString() + "%";
                        step = 1;
                    }
                    try
                    {
                        progressBar2.Value++;
                    }
                    catch
                    {

                    }
                    row++;
                    Kolvo = 0;
                    Hoz = comboBox5.Items[i].ToString();
                    SqlCommand command = new SqlCommand("select [Всего израсходовано] from [Дезинфекции] where [Хозяйство] like N'%" + Hoz + "%' and " +
                        "[Дата] like N'___" + month + "%'", con);
                    SqlDataAdapter sda = new SqlDataAdapter(command);
                    DataTable table = new DataTable();
                    sda.Fill(table);

                    for (int x = 0; x < table.Rows.Count; x++)
                    {
                        Kolvo += Convert.ToInt32(table.Rows[x][0].ToString());

                    }
                    wSheet.Cells[row, column] = Kolvo.ToString();
                }
            }
            con.Close();
            progressBar2.Value = progressBar2.Maximum;
            label55.Text = "100%";
            Thread.Sleep(100);
            panel5.Visible = false;
            wSheet.Cells[46, 2] = "Дата составления отчета: " + dateTime.ToShortDateString();
            wSheet.Cells[47, 2] = "Директор ветеринарной станции ______________";
            wSheet.Cells[47, 3] = "Меджитов Э.Н.";




            exApp.ActiveWorkbook.SaveAs(@"C:\Ветстанция\Противоэпизоотический журнал\Отчет по дезинфекциям от " + dateTime.ToShortDateString() + ".xlsx");

            //Завершение работы
            exApp.Visible = true;
            panel2.Visible = false;
        }

        private void panel5_VisibleChanged(object sender, EventArgs e)
        {
            progressBar2.Minimum = 0;
            progressBar2.Maximum = 429;
            progressBar2.Value = 0;
            label55.Text = "1%";
        }

        private void button15_Click(object sender, EventArgs e)
        {
            panel6.Visible = true;

            int step = 1;
            int Procent = 1;

            //TODO: Вывод в эксель
            //Создание экземпляра приложения
            Excel.Application exApp = new Excel.Application();
            exApp.Visible = false;
            //Создание активной книги и листа
            exApp.Workbooks.Add(@AppDomain.CurrentDomain.BaseDirectory + @"Шаблоны\Отчет дератизации.xlsx");
            Excel.Worksheet wSheet = (Excel.Worksheet)exApp.ActiveSheet;
            wSheet.Name = "Дератизации";

            con.Open();

            //Создание переменных для заполнения
            int number = 1;
            DateTime dateTime = new DateTime();
            dateTime = DateTime.Now;
            //Заполнение данных
            string Hoz = "";
            int Kolvo = 0;
            int monther = 0;
            int row = 2;
            for (int column = 3; column < 14; column++)
            {

                row = 2;
                monther++;
                string month = monther.ToString();
                if (month.Length == 1)
                {
                    month = "0" + month;
                }
                for (int i = 0; i < 39; i++)
                {
                    step++;
                    if (step > 5)
                    {
                        Procent++;
                        label57.Text = Procent.ToString() + "%";
                        step = 1;
                    }
                    try
                    {
                        progressBar3.Value++;
                    }
                    catch
                    {

                    }
                    row++;
                    Kolvo = 0;
                    Hoz = comboBox5.Items[i].ToString();
                    SqlCommand command = new SqlCommand("select [Всего израсходовано] from [Дератизации] where [Хозяйство] like N'%" + Hoz + "%' and " +
                        "[Дата] like N'___" + month + "%'", con);
                    SqlDataAdapter sda = new SqlDataAdapter(command);
                    DataTable table = new DataTable();
                    sda.Fill(table);

                    for (int x = 0; x < table.Rows.Count; x++)
                    {
                        Kolvo += Convert.ToInt32(table.Rows[x][0].ToString());

                    }
                    wSheet.Cells[row, column] = Kolvo.ToString();
                }
            }
            con.Close();
            progressBar3.Value = progressBar3.Maximum;
            label57.Text = "100%";
            Thread.Sleep(1000);
            panel6.Visible = false;
            wSheet.Cells[46, 2] = "Дата составления отчета: " + dateTime.ToShortDateString();
            wSheet.Cells[47, 2] = "Директор ветеринарной станции ______________";
            wSheet.Cells[47, 3] = "Меджитов Э.Н.";




            exApp.ActiveWorkbook.SaveAs(@"C:\Ветстанция\Противоэпизоотический журнал\Отчет по дератизациям от " + dateTime.ToShortDateString() + ".xlsx");

            //Завершение работы
            exApp.Visible = true;
            panel2.Visible = false;
        }

        private void panel6_VisibleChanged(object sender, EventArgs e)
        {
            progressBar3.Minimum = 0;
            progressBar3.Maximum = 429;
            progressBar3.Value = 0;
            label57.Text = "1%";
        }

        private void свестиТаблицыToolStripMenuItem_Click(object sender, EventArgs e)
        {
            System.Diagnostics.Stopwatch myStopwatch = new System.Diagnostics.Stopwatch();
            myStopwatch.Start(); //запуск

            
            //TODO: Вывод в эксель
            //Создание экземпляра приложения
            Excel.Application exApp = new Excel.Application();
            exApp.Visible = false;
            //Создание активной книги и листа
            exApp.Workbooks.Add(@AppDomain.CurrentDomain.BaseDirectory + @"Шаблоны\Противоэпизоотический журнал.xlsx");
            Excel.Worksheet wSheet = (Excel.Worksheet)exApp.Worksheets[1];

            con.Open();

            //Создание переменных для заполнения
            int number = 1;
            DateTime dateTime = new DateTime();
            dateTime = DateTime.Now;
            //Заполнение данных
            string Hoz = "";
            int Kolvo = 0;
            int monther = 0;
            int row = 2;
            for (int column = 3; column < 14; column++)
            {

                row = 2;
                monther++;
                string month = monther.ToString();
                if (month.Length == 1)
                {
                    month = "0" + month;
                }
                for (int i = 0; i < 39; i++)
                {
                    
                    
                    row++;
                    Kolvo = 0;
                    Hoz = comboBox5.Items[i].ToString();
                    SqlCommand command = new SqlCommand("select [Всего голов] from [Вакцинации] where [Хозяйство] like N'%" + Hoz + "%' and " +
                        "[Дата] like N'___" + month + "%'", con);
                    SqlDataAdapter sda = new SqlDataAdapter(command);
                    DataTable table = new DataTable();
                    sda.Fill(table);

                    for (int x = 0; x < table.Rows.Count; x++)
                    {
                        Kolvo += Convert.ToInt32(table.Rows[x][0].ToString());

                    }
                    wSheet.Cells[row, column] = Kolvo.ToString();
                }
            }
            con.Close();
            
            wSheet.Cells[46, 2] = "Дата составления отчета: " + dateTime.ToShortDateString();
            wSheet.Cells[47, 2] = "Директор ветеринарной станции ______________";
            wSheet.Cells[47, 3] = "Меджитов Э.Н.";

            //Второй лист
            wSheet = (Excel.Worksheet)exApp.Worksheets[2];
            con.Open();

             Hoz = "";
             Kolvo = 0;
             monther = 0;
             row = 2;
            for (int column = 3; column < 14; column++)
            {

                row = 2;
                monther++;
                string month = monther.ToString();
                if (month.Length == 1)
                {
                    month = "0" + month;
                }
                for (int i = 0; i < 39; i++)
                {
                   
                    row++;
                    Kolvo = 0;
                    Hoz = comboBox5.Items[i].ToString();
                    SqlCommand command = new SqlCommand("select [Всего израсходовано] from [Дезинфекции] where [Хозяйство] like N'%" + Hoz + "%' and " +
                        "[Дата] like N'___" + month + "%'", con);
                    SqlDataAdapter sda = new SqlDataAdapter(command);
                    DataTable table = new DataTable();
                    sda.Fill(table);

                    for (int x = 0; x < table.Rows.Count; x++)
                    {
                        Kolvo += Convert.ToInt32(table.Rows[x][0].ToString());

                    }
                    wSheet.Cells[row, column] = Kolvo.ToString();
                }
            }
            con.Close();
            
            panel5.Visible = false;
            wSheet.Cells[46, 2] = "Дата составления отчета: " + dateTime.ToShortDateString();
            wSheet.Cells[47, 2] = "Директор ветеринарной станции ______________";
            wSheet.Cells[47, 3] = "Меджитов Э.Н.";

            //Третий лист
            wSheet = (Excel.Worksheet)exApp.Worksheets[3];
            con.Open();

            Hoz = "";
            Kolvo = 0;
            monther = 0;
            row = 2;
            for (int column = 3; column < 14; column++)
            {

                row = 2;
                monther++;
                string month = monther.ToString();
                if (month.Length == 1)
                {
                    month = "0" + month;
                }
                for (int i = 0; i < 39; i++)
                {

                    row++;
                    Kolvo = 0;
                    Hoz = comboBox5.Items[i].ToString();
                    SqlCommand command = new SqlCommand("select [Всего израсходовано] from [Дератизации] where [Хозяйство] like N'%" + Hoz + "%' and " +
                        "[Дата] like N'___" + month + "%'", con);
                    SqlDataAdapter sda = new SqlDataAdapter(command);
                    DataTable table = new DataTable();
                    sda.Fill(table);

                    for (int x = 0; x < table.Rows.Count; x++)
                    {
                        Kolvo += Convert.ToInt32(table.Rows[x][0].ToString());

                    }
                    wSheet.Cells[row, column] = Kolvo.ToString();
                }
            }
            con.Close();

            panel5.Visible = false;
            wSheet.Cells[46, 2] = "Дата составления отчета: " + dateTime.ToShortDateString();
            wSheet.Cells[47, 2] = "Директор ветеринарной станции ______________";
            wSheet.Cells[47, 3] = "Меджитов Э.Н.";

            myStopwatch.Stop();

            exApp.ActiveWorkbook.SaveAs(@"C:\Ветстанция\Противоэпизоотический журнал\Противоэпизоотический журнал на " + dateTime.ToShortDateString() + ".xlsx");

            exApp.Visible = true;
            panel2.Visible = false;
        }

        private void button9_Click(object sender, EventArgs e)
        {
            Word.Application wdApp = new Word.Application();
            Word.Document wdDoc = (Word.Document)wdApp.Documents.Add(AppDomain.CurrentDomain.BaseDirectory + @"Шаблоны\Оповещение.docx");

            wdApp.Visible = false;

            ReplaceWordStub("#date", DateTime.Now.ToShortDateString(), wdDoc);
            ReplaceWordStub("#date1", DateTime.Now.ToShortDateString(), wdDoc);

            //таблица
            wdApp.Selection.Find.Execute("{table}");
            Word.Range wordRange = wdApp.Selection.Range;

            int kolvo = 0;
            for (int i = 0; i < dataGridView1.Rows.Count; i++)
            {

                if (dataGridView1.Rows[i].DefaultCellStyle.BackColor == Color.Red)
                {
                    kolvo++;
                }
            }

            var wordTable = wdDoc.Tables.Add(wordRange,
            (kolvo+1), dataGridView1.Columns.Count);
            wordTable.Borders.Enable = 1;
            wordTable.Cell(1, 1).Range.Text = "№ п/п";
            wordTable.Cell(1, 2).Range.Text = "Дата";
            wordTable.Cell(1, 3).Range.Text = "Хозяйство";
            wordTable.Cell(1, 4).Range.Text = "Врач";
            wordTable.Cell(1, 5).Range.Text = "Старший врач";
            wordTable.Cell(1, 6).Range.Text = "Начальник участка";
            wordTable.Cell(1, 7).Range.Text = "Животные";
            wordTable.Cell(1, 8).Range.Text = "Против заболевания";
            wordTable.Cell(1, 9).Range.Text = "Препарат";
            wordTable.Cell(1, 10).Range.Text = "Доза (мл.)";
            wordTable.Cell(1, 11).Range.Text = "Способ ввода";
            wordTable.Cell(1, 12).Range.Text = "Всего голов";
            wordTable.Cell(1, 13).Range.Text = "Срок годности";

            int j = 2;
            int k = 0;
            for (int i = 0; i < dataGridView1.Rows.Count; i++)
            {
                
                if (dataGridView1.Rows[i].DefaultCellStyle.BackColor == Color.Red)
                {
                    for ( k = 0; k < dataGridView1.Columns.Count; k++)
                    {
                        wordTable.Cell(j, k + 1).Range.Text = dataGridView1.Rows[i].Cells[k].Value.ToString();
                        
                    }
                    j++;
                }
            }
            wdApp.Visible = true;

        }

        private void button14_Click(object sender, EventArgs e)
        {
            Word.Application wdApp = new Word.Application();
            Word.Document wdDoc = (Word.Document)wdApp.Documents.Add(AppDomain.CurrentDomain.BaseDirectory + @"Шаблоны\Оповещение дезинфекции.docx");

            wdApp.Visible = false;

            ReplaceWordStub("#date", DateTime.Now.ToShortDateString(), wdDoc);
            ReplaceWordStub("#date1", DateTime.Now.ToShortDateString(), wdDoc);

            //таблица
            wdApp.Selection.Find.Execute("{table}");
            Word.Range wordRange = wdApp.Selection.Range;

            int kolvo = 0;
            for (int i = 0; i < dataGridView2.Rows.Count; i++)
            {

                if (dataGridView2.Rows[i].DefaultCellStyle.BackColor == Color.Red)
                {
                    kolvo++;
                }
            }

            var wordTable = wdDoc.Tables.Add(wordRange,
            (kolvo + 1), dataGridView2.Columns.Count);
            wordTable.Borders.Enable = 1;
            wordTable.Cell(1, 1).Range.Text = "№ п/п";
            wordTable.Cell(1, 2).Range.Text = "Дата";
            wordTable.Cell(1, 3).Range.Text = "Хозяйство";
            wordTable.Cell(1, 4).Range.Text = "Врач";
            wordTable.Cell(1, 5).Range.Text = "Старший врач";
            wordTable.Cell(1, 6).Range.Text = "Начальник участка";
            wordTable.Cell(1, 7).Range.Text = "Помещения";
            wordTable.Cell(1, 8).Range.Text = "Площадь (м. кв.)";
            wordTable.Cell(1, 9).Range.Text = "Препарат";
            wordTable.Cell(1, 10).Range.Text = "Концентрация (%)";
            wordTable.Cell(1, 11).Range.Text = "Способ ввода";
            wordTable.Cell(1, 12).Range.Text = "Расход препарата";
            wordTable.Cell(1, 13).Range.Text = "Всего израсходовано";
            wordTable.Cell(1, 14).Range.Text = "Срок годности";

            int j = 2;
            int k = 0;
            for (int i = 0; i < dataGridView2.Rows.Count; i++)
            {

                if (dataGridView2.Rows[i].DefaultCellStyle.BackColor == Color.Red)
                {
                    for (k = 0; k < dataGridView2.Columns.Count; k++)
                    {
                        wordTable.Cell(j, k + 1).Range.Text = dataGridView2.Rows[i].Cells[k].Value.ToString();

                    }
                    j++;
                }
            }
            wdApp.Visible = true;

        }
    }
}
