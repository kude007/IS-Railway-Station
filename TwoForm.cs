using MySql.Data.MySqlClient;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace IS_Railway_Station_BI50_1_23
{
    public partial class SighUpForm : Form
    {
        public SighUpForm()
        {
            InitializeComponent();
            SignUpButtonSUF.Enabled = false;

            SurnameTextBox.TextChanged += AllFields_TextChanged;
            NameTextBox.TextChanged += AllFields_TextChanged;
            PatronymicTextBox.TextChanged += AllFields_TextChanged;
            EmailTextBox.TextChanged += AllFields_TextChanged;
            PasswordTextBox.TextChanged += AllFields_TextChanged;
            PPasswordTextBox.TextChanged += AllFields_TextChanged;

        }


        // Функция генерации email по ФИО
        


        private void AllFields_TextChanged(object sender, EventArgs e)
        {
            // Если изменяется одно из полей ФИО, генерируем email
            if (sender == SurnameTextBox && sender == NameTextBox && sender == PatronymicTextBox)
            {
                GenerateEmailFromFIO();
            }

            Activate(); // Активируем кнопку при изменении любого поля

        }
        



        private void GenerateEmailFromFIO()
        {
            // Генерируем email только если поле email пустое И все три поля ФИО заполнены
            if (string.IsNullOrWhiteSpace(EmailTextBox.Text) &&
                !string.IsNullOrWhiteSpace(SurnameTextBox.Text) &&
                !string.IsNullOrWhiteSpace(NameTextBox.Text))
            {
                string surname = SurnameTextBox.Text.Trim().ToLower();
                string nameInitial = NameTextBox.Text.Trim().Substring(0, 1).ToLower();
                string patronymicInitial = NameTextBox.Text.Trim().Substring(0, 1).ToLower();

                // Формируем email по шаблону
                string email = patronymicInitial = $"{surname}-{nameInitial}-{patronymicInitial}@railway.com";

                EmailTextBox.Text = email;
            }
        }


        private void Activate()
        {
            SignUpButtonSUF.Enabled = EmailTextBox.Text.Length > 0 && NameTextBox.Text.Length > 0 && PasswordTextBox.Text.Length > 0 && PPasswordTextBox.Text.Length > 0;
        }

        public static class MD5Helper
        {
            // Метод для создания хеша MD5
            public static string CreateMD5Hash(string input)
            {
                using (var md5 = MD5.Create())
                {
                    // Преобразуем строку в массив байтов
                    byte[] inputBytes = Encoding.UTF8.GetBytes(input);

                    // Вычисляем хеш
                    byte[] hashBytes = md5.ComputeHash(inputBytes);

                    // Преобразуем байты в строку Base64
                    return Convert.ToBase64String(hashBytes);
                }
            }
        }
        internal class DataBase
        {
            // Строка подключения к вашей конкретной БД railway_station
            MySqlConnection connection = new MySqlConnection("server=localhost;port=3306;username=root;password=;database=railway_station");

            public void openConnection()
            {
                if (connection.State == System.Data.ConnectionState.Closed)
                    connection.Open();
            }

            public void closeConnection()
            {
                if (connection.State == System.Data.ConnectionState.Open)
                    connection.Close();
            }

            public MySqlConnection getConnection()
            {
                return connection;
            }
        }

        private void SignUpButtonClickSUF(object sender, EventArgs e)
        {
            try
            {
                DataBase db = new DataBase(); // Создание объекта базы данных
                DataTable dt = new DataTable(); // Создание объекта таблицы
                MySqlDataAdapter adapter = new MySqlDataAdapter(); // Создание объекта адаптера

                // Проверка на пустые поля
                if (EmailTextBox.Text == "" || NameTextBox.Text == "" || PasswordTextBox.Text == "" || PPasswordTextBox.Text == "")
                {
                    MessageBox.Show("Заполните все поля!");
                    return;
                }

                // Проверка совпадения паролей
                if (PasswordTextBox.Text != PPasswordTextBox.Text)
                {
                    MessageBox.Show("Пароли не совпадают!");
                    return;
                }

                // Проверка существования email
                MySqlCommand checkCmd = new MySqlCommand(
                    "SELECT * FROM `rabotniki` WHERE `e-mail` = @uE",
                    db.getConnection()
                );
                checkCmd.Parameters.Add("@uE", MySqlDbType.VarChar).Value = EmailTextBox.Text;

                adapter.SelectCommand = checkCmd;
                adapter.Fill(dt);

                if (dt.Rows.Count > 0) // Если email уже существует
                {
                    MessageBox.Show("Этот email уже зарегистрирован!");
                    return;
                }

                // Регистрация нового пользователя
                string enteredPasswordHash = MD5Helper.CreateMD5Hash(PasswordTextBox.Text);

                MySqlCommand regCmd = new MySqlCommand("INSERT INTO `rabotniki` (`surname`, `name`, `patronymic`, `e-mail`, `password`) " + "VALUES (@uS, @uN, @uP, @uE, @uPass)", db.getConnection() );

                regCmd.Parameters.Add("@uS", MySqlDbType.VarChar).Value = SurnameTextBox.Text;
                regCmd.Parameters.Add("@uN", MySqlDbType.VarChar).Value = NameTextBox.Text;
                regCmd.Parameters.Add("@uP", MySqlDbType.VarChar).Value = PatronymicTextBox.Text;
                regCmd.Parameters.Add("@uE", MySqlDbType.VarChar).Value = EmailTextBox.Text;
                regCmd.Parameters.Add("@uPass", MySqlDbType.VarChar).Value = enteredPasswordHash; // Хеш пароля

                adapter.SelectCommand = regCmd;
                adapter.Fill(dt);

                MessageBox.Show("Регистрация успешна!");
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка: {ex.Message}");
            }
        }

        

        

        private void LoginButtonClickSUF(object sender, EventArgs e)
        {
            EnterForm appForm = new EnterForm();
            appForm.Show();
            this.Hide();
        }
    }
}
