using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using static System.Windows.Forms.VisualStyles.VisualStyleElement.StartPanel;

namespace ASM_Final_7400_SE08201_NguyenVanKien
{
    public partial class Login : Form
    {
        SqlConnection conn;
        public Login()
        {
            InitializeComponent();
            conn = new SqlConnection("Server=LAPTOP-H48KCRUE;Database=StoreX_SalesDB; integrated security=true");
        }

        private void btnExit_Click(object sender, EventArgs e)
        {
            if (MessageBox.Show(this, "Do u want to exit?", "Question", MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes)
            {
                this.Close();
                Environment.Exit(0);
            }
        }


        public static string UserRole = "";
        public static int LoggedEmployeeId = 0;
        public static string LoggedEmployeeName = "";

        private void btnLogin_Click(object sender, EventArgs e)
        {
            string sql = "select employeeId,employeeName, username, password, role " +
                 "from employee " +
                 "where username = @user and password = @pass";

            SqlCommand cmd = new SqlCommand(sql, conn);
            cmd.Parameters.AddWithValue("@user", txtUsername.Text);
            cmd.Parameters.AddWithValue("@pass", txtPassword.Text);

            conn.Open();
            SqlDataReader dr = cmd.ExecuteReader();

            if (dr.Read())
            {

                Login.LoggedEmployeeId = Convert.ToInt32(dr["employeeId"]);
                Login.LoggedEmployeeName = dr["employeeName"].ToString();

                // Lấy Role trực tiếp từ cột role trong bảng employee
                Login.UserRole = dr["role"].ToString();   // Admin / Sales / Warehouse

                MessageBox.Show("Login success!", "Result", MessageBoxButtons.OK, MessageBoxIcon.Information);

                // Mở MainForm
                Admin admin = new Admin();
                admin.Show();

                this.Hide();   // Ẩn form login
            }
            else
            {
                MessageBox.Show("Incorrect username or password!",
                                "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }

            conn.Close();
        }


        //private void btnLogin_Click(object sender, EventArgs e)
        //{
        //    conn.Open();
        //    string username = txtUsername.Text;
        //    string password = txtPassword.Text;
        //    string query = "select * from tblAccounts where username = @u and user_password = @p";
        //    SqlCommand cmd = new SqlCommand(query, conn);

        //    cmd.Parameters.Add("@u", SqlDbType.VarChar);
        //    cmd.Parameters["@u"].Value = txtUsername.Text;

        //    cmd.Parameters.Add("@p", SqlDbType.VarChar);
        //    cmd.Parameters["@p"].Value = txtPassword.Text;

        //    SqlDataReader reader = cmd.ExecuteReader();

        //    if (reader.Read() == true)
        //    {
        //        string role = reader["user_role"].ToString();

        //        if (role == "admin")
        //        {
        //            MessageBox.Show(this, "Welcome Admin", "Result", MessageBoxButtons.OK, MessageBoxIcon.Information);
        //            this.Hide();
        //            Admin admin = new Admin();
        //            admin.ShowDialog();
        //            this.Dispose();
        //        }

        //        if (role == "user")
        //        {
        //            MessageBox.Show(this, "Welcome Sales staff", "Result", MessageBoxButtons.OK, MessageBoxIcon.Information);
        //            this.Hide();
        //            Sale sale = new Sale();
        //            sale.ShowDialog();
        //            this.Dispose();
        //        }

        //        if (role == "test")
        //        {
        //            MessageBox.Show(this, "Welcome Warehouse staff", "Result", MessageBoxButtons.OK, MessageBoxIcon.Information);
        //            this.Hide();
        //            Warehouse warehouse = new Warehouse();
        //            warehouse.ShowDialog();
        //            this.Dispose();
        //        }
        //    }
        //    conn.Close();
        //}
    }
}

