using System;
using System.Data;
using System.Data.OleDb;
using System.Drawing;
using System.Windows.Forms;

namespace Lab11_Variant2
{
    public partial class Form1 : Form
    {
        // Змінні для роботи з БД
        OleDbConnection connection;
        OleDbDataAdapter adapter;
        DataTable table;

        // Змінні для інтерфейсу
        DataGridView dgvCars;
        TextBox txtBrand, txtRegNumber, txtDriver, txtYear, txtSearch;
        Button btnAdd, btnReport1, btnReport2, btnSearch, btnRefresh;

        // Оновлений шлях до твоєї бази даних
        string dbPath = @"C:\Users\timpr\ssss\2curse\OOP 1curse\lb11\TransportBase.mdb.accdb";

        public Form1()
        {
            // 1. Налаштування вікна та створення інтерфейсу
            this.Text = "Автотранспортне підприємство";
            this.Size = new Size(800, 600);
            this.StartPosition = FormStartPosition.CenterScreen;
            InitializeUI();

            // 2. Підключення до бази даних (використовуємо ACE.OLEDB для підтримки .accdb)
            string connString = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" + dbPath;
            connection = new OleDbConnection(connString);

            // 3. Завантаження всіх даних при старті
            LoadData("SELECT * FROM Cars");
        }

        // Метод завантаження даних
        private void LoadData(string query)
        {
            try
            {
                adapter = new OleDbDataAdapter(query, connection);
                table = new DataTable();
                adapter.Fill(table);
                dgvCars.DataSource = table;
            }
            catch (Exception ex)
            {
                MessageBox.Show("Помилка підключення до БД: " + ex.Message, "Помилка");
            }
        }

        // Обробник: Додавання запису
        private void BtnAdd_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrWhiteSpace(txtBrand.Text) || string.IsNullOrWhiteSpace(txtRegNumber.Text))
            {
                MessageBox.Show("Будь ласка, заповніть хоча б Марку та Номер.", "Увага");
                return;
            }

            try
            {
                string insertQuery = "INSERT INTO Cars (Brand, RegNumber, Driver, ProdYear) VALUES (?, ?, ?, ?)";
                using (OleDbCommand cmd = new OleDbCommand(insertQuery, connection))
                {
                    cmd.Parameters.AddWithValue("?", txtBrand.Text);
                    cmd.Parameters.AddWithValue("?", txtRegNumber.Text);
                    cmd.Parameters.AddWithValue("?", txtDriver.Text);

                    int year = 0;
                    int.TryParse(txtYear.Text, out year);
                    cmd.Parameters.AddWithValue("?", year);

                    connection.Open();
                    cmd.ExecuteNonQuery();
                    connection.Close();
                }

                MessageBox.Show("Дані успішно додано!");
                txtBrand.Clear(); txtRegNumber.Clear(); txtDriver.Clear(); txtYear.Clear();
                LoadData("SELECT * FROM Cars");
            }
            catch (Exception ex)
            {
                if (connection.State == ConnectionState.Open) connection.Close();
                MessageBox.Show("Помилка додавання: " + ex.Message);
            }
        }

        // Обробник: Пошук за маркою
        private void BtnSearch_Click(object sender, EventArgs e)
        {
            string keyword = txtSearch.Text;
            LoadData($"SELECT * FROM Cars WHERE Brand LIKE '%{keyword}%'");
        }

        // Обробник: Звіт 1 - Нові авто (після 2015 року)
        private void BtnReport1_Click(object sender, EventArgs e)
        {
            LoadData("SELECT * FROM Cars WHERE ProdYear >= 2015");
        }

        // Обробник: Звіт 2 - Сортування за водіями
        private void BtnReport2_Click(object sender, EventArgs e)
        {
            LoadData("SELECT Driver AS Водій, Brand AS Марка, RegNumber AS Номер FROM Cars ORDER BY Driver");
        }

        // Обробник: Скинути фільтри
        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            LoadData("SELECT * FROM Cars");
            txtSearch.Clear();
        }

        // --- Автоматичне створення елементів інтерфейсу ---
        private void InitializeUI()
        {
            // Таблиця для відображення
            dgvCars = new DataGridView() { Location = new Point(20, 20), Size = new Size(740, 300), AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill };
            this.Controls.Add(dgvCars);

            // Поля вводу даних
            int startY = 340;
            this.Controls.Add(new Label() { Text = "Марка:", Location = new Point(20, startY), AutoSize = true });
            txtBrand = new TextBox() { Location = new Point(80, startY), Width = 120 };
            this.Controls.Add(txtBrand);

            this.Controls.Add(new Label() { Text = "Номер:", Location = new Point(220, startY), AutoSize = true });
            txtRegNumber = new TextBox() { Location = new Point(280, startY), Width = 120 };
            this.Controls.Add(txtRegNumber);

            this.Controls.Add(new Label() { Text = "Водій:", Location = new Point(420, startY), AutoSize = true });
            txtDriver = new TextBox() { Location = new Point(480, startY), Width = 120 };
            this.Controls.Add(txtDriver);

            this.Controls.Add(new Label() { Text = "Рік:", Location = new Point(620, startY), AutoSize = true });
            txtYear = new TextBox() { Location = new Point(660, startY), Width = 80 };
            this.Controls.Add(txtYear);

            // Кнопка додавання запису
            btnAdd = new Button() { Text = "Додати запис", Location = new Point(20, 380), Size = new Size(150, 40) };
            btnAdd.Click += BtnAdd_Click;
            this.Controls.Add(btnAdd);

            // Елементи пошуку
            this.Controls.Add(new Label() { Text = "Пошук за маркою:", Location = new Point(20, 440), AutoSize = true });
            txtSearch = new TextBox() { Location = new Point(140, 435), Width = 150 };
            this.Controls.Add(txtSearch);

            btnSearch = new Button() { Text = "Знайти", Location = new Point(300, 433), Size = new Size(100, 25) };
            btnSearch.Click += BtnSearch_Click;
            this.Controls.Add(btnSearch);

            // Кнопки звітів
            btnReport1 = new Button() { Text = "Звіт: Авто >= 2015 р.", Location = new Point(420, 400), Size = new Size(160, 40) };
            btnReport1.Click += BtnReport1_Click;
            this.Controls.Add(btnReport1);

            btnReport2 = new Button() { Text = "Звіт: Водії (сортування)", Location = new Point(600, 400), Size = new Size(160, 40) };
            btnReport2.Click += BtnReport2_Click;
            this.Controls.Add(btnReport2);

            btnRefresh = new Button() { Text = "Оновити таблицю (скинути звіти)", Location = new Point(420, 460), Size = new Size(340, 30) };
            btnRefresh.Click += BtnRefresh_Click;
            this.Controls.Add(btnRefresh);
        }
    }
}