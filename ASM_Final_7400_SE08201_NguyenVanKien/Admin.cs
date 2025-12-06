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
using ClosedXML.Excel;


namespace ASM_Final_7400_SE08201_NguyenVanKien
{
    public partial class Admin : Form
    {
        SqlConnection conn;
        public Admin()

        {
            InitializeComponent();

            conn = new SqlConnection("Server = LAPTOP-H48KCRUE; Database = StoreX_SalesDB; integrated security=true");
            

        }


        private void RoleLogin()
        {
            if (Login.UserRole == "Admin")
            {
                // Admin full quyền
                tabEmployee.Enabled = true;
                tabProduct.Enabled = true;
                tabControl1.Enabled = true;
                tabOrder.Enabled = true;
                tabCustomer.Enabled = true;
                tabSupplier.Enabled = true;
            }
            else if (Login.UserRole == "Sales")
            {
                // Sales không được dùng tab Employee
                tabEmployee.Enabled = false;

                
                tabProduct.Enabled = true;
                tabOrder.Enabled = true;
                tabCustomer.Enabled = true;

                tabControl1.SelectedTab = tabProduct;
            }
            else if (Login.UserRole == "Warehouse")
            {
                // Warehouse chỉ được dùng tab Product
                tabEmployee.Enabled = false;
                
                tabOrder.Enabled = false;
                tabCustomer.Enabled = false;

                tabProduct.Enabled = true;

                tabControl1.SelectedTab = tabProduct;
            }
        }


        //Product
        public void GetCategories()
        {
            string sql = "select categoryId,categoryName from category";
            DataTable table = new DataTable();
            SqlDataAdapter adapter = new SqlDataAdapter(sql, conn);
            adapter.Fill(table);
            cbCategory.DataSource = table;
            cbCategory.DisplayMember = "categoryName";
            cbCategory.ValueMember = "categoryId";
        }

        public void GetSuppliers()
        {
            string sql = "select supplierId,supplierName from supplier";
            DataTable table = new DataTable();
            SqlDataAdapter adapter = new SqlDataAdapter(sql, conn);
            adapter.Fill(table);
            cbSupplier.DataSource = table;
            cbSupplier.DisplayMember = "supplierName";
            cbSupplier.ValueMember = "supplierId";
        }

        public void ClearData()
        {
            txtProductID.Text = "";
            txtProductName.Clear();
            txtProductQuantity.Text = "";
        }

        public void FillProductData()
        {
            //string sql = "select * from product";
            string sql = "select p.productId,p.productName,c.categoryId,c.categoryName,s.supplierId,s.supplierName,p.unitPrice,p.quantity \r\nfrom category c \r\njoin product p on c.categoryId=p.categoryId \r\njoin supplier s on p.supplierId=s.supplierId";

            DataTable tbl = new DataTable();
            SqlDataAdapter sqlDataAdapter = new SqlDataAdapter(sql, conn);
            sqlDataAdapter.Fill(tbl);
            dgvProduct.DataSource = tbl;
            dgvProduct.Columns["categoryId"].Visible = false;
            dgvProduct.Columns["supplierID"].Visible = false;
        }

        

        private void btnResetProduct_Click(object sender, EventArgs e)
        {
            ClearData();
        }

        private void btnDeleteProduct_Click(object sender, EventArgs e)
        {
            if (MessageBox.Show(this, "Do u want to delete?", "Question", MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes)
            {
                conn.Open();
                string delete = "delete from product where productId = @pid";
                SqlCommand cmd = new SqlCommand(delete, conn);

                cmd.Parameters.Add("@pid", SqlDbType.Int);
                cmd.Parameters["@pid"].Value = txtProductID.Text;

                cmd.ExecuteNonQuery();

                MessageBox.Show("Deleted success", "Result", MessageBoxButtons.OK, MessageBoxIcon.Information);
                FillProductData();
                ClearData();
                conn.Close();
            }
        }
        private void btnUpdateProduct_Click(object sender, EventArgs e)
        {
            if (MessageBox.Show(this, "Do u want to edit?", "Question", MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes)
            {
                conn.Open();
                string update = "update product set productName = @name, quantity = @quantity,unitPrice=@price, categoryId = @cateid, supplierId = @supid where productId = @id";
                SqlCommand cmd = new SqlCommand(update, conn);

                cmd.Parameters.Add("@id", SqlDbType.Int);
                cmd.Parameters["@id"].Value = txtProductID.Text;

                cmd.Parameters.Add("@name", SqlDbType.VarChar);
                cmd.Parameters["@name"].Value = txtProductName.Text;

                cmd.Parameters.Add("@quantity", SqlDbType.Int);
                cmd.Parameters["@quantity"].Value = txtProductQuantity.Text;

                cmd.Parameters.Add("@price", SqlDbType.Decimal);
                cmd.Parameters["@price"].Value = txtProductPrice.Text;

                cmd.Parameters.Add("@cateid", SqlDbType.Int);
                cmd.Parameters["@cateid"].Value = cbCategory.SelectedValue.ToString();

                cmd.Parameters.Add("@supid", SqlDbType.Int);
                cmd.Parameters["@supid"].Value = cbSupplier.SelectedValue.ToString();

                int i = cmd.ExecuteNonQuery();

                if (i > 0)
                {
                    MessageBox.Show("Updated success", "Result", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    FillProductData();
                    ClearData();
                    conn.Close();
                }
            }
        }

        private void btnAddProduct_Click(object sender, EventArgs e)
        {
            conn.Open();
            string insert = "insert into product values ( @name, @cateid, @supid,@price, @quantity)";
            SqlCommand cmd = new SqlCommand(insert, conn);

            //cmd.Parameters.Add("@id", SqlDbType.Int);
            //cmd.Parameters["@id"].Value = txtProductID.Text;

            cmd.Parameters.Add("@name", SqlDbType.VarChar);
            cmd.Parameters["@name"].Value = txtProductName.Text;

            cmd.Parameters.Add("@quantity", SqlDbType.Int);
            cmd.Parameters["@quantity"].Value = txtProductQuantity.Text;

            cmd.Parameters.Add("@price", SqlDbType.Decimal);
            cmd.Parameters["@price"].Value = txtProductPrice.Text;

            cmd.Parameters.Add("@cateid", SqlDbType.Int);
            cmd.Parameters["@cateid"].Value = cbCategory.SelectedValue.ToString();

            cmd.Parameters.Add("@supid", SqlDbType.Int);
            cmd.Parameters["@supid"].Value = cbSupplier.SelectedValue.ToString();

            cmd.ExecuteNonQuery();

            MessageBox.Show("Inserted success", "Result", MessageBoxButtons.OK, MessageBoxIcon.Information);
            FillProductData();
            ClearData();
            conn.Close();
        }

        private void dgvProduct_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            ClearData();
            conn.Close();
        }


        private void btnRefresh_Click(object sender, EventArgs e)
        {
            ClearData();
        }

        private void btnDelete_Click(object sender, EventArgs e)
        {
            if (MessageBox.Show(this, "Do u want to delete?", "Question", MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes)
            {
                conn.Open();
                string delete = "delete from tblProducts where product_id = @pid";
                SqlCommand cmd = new SqlCommand(delete, conn);

                cmd.Parameters.Add("@pid", SqlDbType.Int);
                cmd.Parameters["@pid"].Value = txtProductID.Text;

                cmd.ExecuteNonQuery();

                MessageBox.Show("Deleted success", "Result", MessageBoxButtons.OK, MessageBoxIcon.Information);
                FillProductData();
                ClearData();
                conn.Close();
            }
        }

        private void btnUpdate_Click(object sender, EventArgs e)
        {
            if (MessageBox.Show(this, "Do u want to edit?", "Question", MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes)
            {
                conn.Open();
                string update = "update tblProducts set product_name = @name, quantity = @quantity, category_id = @cateid, supplier_id = @supid where product_id = @id";
                SqlCommand cmd = new SqlCommand(update, conn);

                cmd.Parameters.Add("@id", SqlDbType.Int);
                cmd.Parameters["@id"].Value = txtProductID.Text;

                cmd.Parameters.Add("@name", SqlDbType.VarChar);
                cmd.Parameters["@name"].Value = txtProductName.Text;

                cmd.Parameters.Add("@quantity", SqlDbType.Int);
                cmd.Parameters["@quantity"].Value = txtProductQuantity.Text;

                cmd.Parameters.Add("@cateid", SqlDbType.Int);
                cmd.Parameters["@cateid"].Value = cbCategory.SelectedValue.ToString();

                cmd.Parameters.Add("@supid", SqlDbType.Int);
                cmd.Parameters["@supid"].Value = cbSupplier.SelectedValue.ToString();

                int i = cmd.ExecuteNonQuery();

                if (i > 0)
                {
                    MessageBox.Show("Updated success", "Result", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    FillProductData();
                    ClearData();
                    conn.Close();
                }
            }
        }
        

        private void btnExit_Click(object sender, EventArgs e)
        {
            if (MessageBox.Show(this, "Do u want to exit?", "Question", MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes)
            {
                Login login = new Login();
                login.Show();

            }
        }

        private void dgvProduct_CellClick_1(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex >= 0)
            {
                DataGridViewRow row = this.dgvProduct.Rows[e.RowIndex];
                txtProductID.Text = row.Cells["productId"].Value.ToString();
                txtProductName.Text = row.Cells["productName"].Value.ToString();
                txtProductQuantity.Text = row.Cells["quantity"].Value.ToString();
                cbCategory.SelectedValue = row.Cells["categoryId"].Value.ToString();
                cbSupplier.SelectedValue = row.Cells["supplierId"].Value.ToString();
            }
        }




        private void Admin_Load(object sender, EventArgs e)
        {
            conn.Open();
            MessageBox.Show("Connect successfully");
            conn.Close();
            FillProductData();
            GetCategories();
            GetSuppliers();
            LoadRoleData();
            RoleLogin();
            FillOrderData();
            FillSupplierData();
            FillCustomerData();
            FillEmployeeData();
            GetCustomer();
            GetPaymentMothod();
            GetProduct();
            FillCategoryData();
        }
        //Category
        public void FillCategoryData()
        {
            string sql = "select * from category";
            DataTable tbl = new DataTable();
            SqlDataAdapter sqlDataAdapter = new SqlDataAdapter(sql, conn);
            sqlDataAdapter.Fill(tbl);
            dgvCategory.DataSource = tbl;
        }

        

        private void btnAddCategory_Click(object sender, EventArgs e)
        {
            conn.Open();
            string insert = "insert into category values ( @name, @description)";
            SqlCommand cmd = new SqlCommand(insert, conn);

            //cmd.Parameters.Add("@id", SqlDbType.Int);
            //cmd.Parameters["@id"].Value = txtCategoryID.Text;

            cmd.Parameters.Add("@name", SqlDbType.VarChar);
            cmd.Parameters["@name"].Value = txtCategoryName.Text;

            cmd.Parameters.Add("@description", SqlDbType.VarChar);
            cmd.Parameters["@description"].Value = txtCategoryDescription.Text;

            cmd.ExecuteNonQuery();

            MessageBox.Show("Inserted success", "Result", MessageBoxButtons.OK, MessageBoxIcon.Information);
            FillCategoryData();
            ClearData();
            conn.Close();
        }

        private void btnUpdateCategory_Click(object sender, EventArgs e)
        {
            if (MessageBox.Show(this, "Do u want to edit?", "Question", MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes)
            {
                conn.Open();
                string update = "update category set categoryName = @name, description = @description where categoryId = @id";
                SqlCommand cmd = new SqlCommand(update, conn);

                cmd.Parameters.Add("@id", SqlDbType.Int);
                cmd.Parameters["@id"].Value = txtCategoryID.Text;

                cmd.Parameters.Add("@name", SqlDbType.VarChar);
                cmd.Parameters["@name"].Value = txtCategoryName.Text;

                cmd.Parameters.Add("@description", SqlDbType.VarChar);
                cmd.Parameters["@description"].Value = txtCategoryDescription.Text;

                int i = cmd.ExecuteNonQuery();

                if (i > 0)
                {
                    MessageBox.Show("Updated success", "Result", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    FillProductData();
                    ClearData();
                    conn.Close();
                }
            }
        }

        private void btnDeleteCategory_Click(object sender, EventArgs e)
        {
            if (MessageBox.Show(this, "Do u want to delete?", "Question", MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes)
            {
                conn.Open();
                string delete = "delete from category where categoryId = @catid";
                SqlCommand cmd = new SqlCommand(delete, conn);

                cmd.Parameters.Add("@catid", SqlDbType.Int);
                cmd.Parameters["@catid"].Value = txtCategoryID.Text;

                cmd.ExecuteNonQuery();

                MessageBox.Show("Deleted success", "Result", MessageBoxButtons.OK, MessageBoxIcon.Information);
                FillProductData();
                ClearData();
                conn.Close();
            }
        }


        //employee

        public void FillEmployeeData()
        {
            string sql = "select * from employee";
            DataTable tbl = new DataTable();
            SqlDataAdapter da = new SqlDataAdapter(sql, conn);
            da.Fill(tbl);
            dgvEmployee.DataSource = tbl;
        }

        private void LoadRoleData()
        {
            cbRole.Items.Clear();

            cbRole.Items.Add("Admin");
            cbRole.Items.Add("Sales");
            cbRole.Items.Add("Warehouse");

            cbRole.SelectedIndex = 0;
        }

        private void btnAddEmployee_Click(object sender, EventArgs e)
        {
            conn.Open();
            string insert = "insert into employee values (@name, @pos, @user, @pass, @role)";
            SqlCommand cmd = new SqlCommand(insert, conn);

            cmd.Parameters.AddWithValue("@name", txtEmployeeName.Text);
            cmd.Parameters.AddWithValue("@pos", txtPosition.Text);
            cmd.Parameters.AddWithValue("@user", txtUsername.Text);
            cmd.Parameters.AddWithValue("@pass", txtPassword.Text);
            cmd.Parameters.AddWithValue("@role", cbRole.Text);

            cmd.ExecuteNonQuery();
            MessageBox.Show("Inserted successfully");

            FillEmployeeData();
            ClearData();
            conn.Close();
        }

        private void btnUpdateEmployee_Click(object sender, EventArgs e)
        {
            conn.Open();
            string update = "update employee set employeeName=@name, position=@pos, username=@user, passwordHash=@pass, role=@role where employeeId=@id";
            SqlCommand cmd = new SqlCommand(update, conn);

            cmd.Parameters.AddWithValue("@id", txtEmployeeID.Text);
            cmd.Parameters.AddWithValue("@name", txtEmployeeName.Text);
            cmd.Parameters.AddWithValue("@pos", txtPosition.Text);
            cmd.Parameters.AddWithValue("@user", txtUsername.Text);
            cmd.Parameters.AddWithValue("@pass", txtPassword.Text);
            cmd.Parameters.AddWithValue("@role", cbRole.Text);

            cmd.ExecuteNonQuery();
            MessageBox.Show("Updated successfully");

            FillEmployeeData();
            ClearData();
            conn.Close();
        }

        private void btnDeleteEmployee_Click(object sender, EventArgs e)
        {
            conn.Open();
            string delete = "delete from employee where employeeId=@id";
            SqlCommand cmd = new SqlCommand(delete, conn);
            cmd.Parameters.AddWithValue("@id", txtEmployeeID.Text);

            cmd.ExecuteNonQuery();
            MessageBox.Show("Deleted successfully");

            FillEmployeeData();
            ClearData();
            conn.Close();
        }

        private void dgvEmployee_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex >= 0)
            {
                DataGridViewRow row = dgvEmployee.Rows[e.RowIndex];
                txtEmployeeID.Text = row.Cells["employeeId"].Value.ToString();
                txtEmployeeName.Text = row.Cells["employeeName"].Value.ToString();
                txtPosition.Text = row.Cells["position"].Value.ToString();
                txtUsername.Text = row.Cells["username"].Value.ToString();
                txtPassword.Text = row.Cells["password"].Value.ToString();
                cbRole.Text = row.Cells["role"].Value.ToString();
            }
        }

        //customer 

        public void FillCustomerData()
        {
            string sql = "select * from customer";
            DataTable tbl = new DataTable();
            SqlDataAdapter da = new SqlDataAdapter(sql, conn);
            da.Fill(tbl);
            dgvCustomer.DataSource = tbl;
        }

        private void btnAddCustomer_Click(object sender, EventArgs e)
        {
            conn.Open();
            string insert = "insert into customer values (@name, @phone, @address)";
            SqlCommand cmd = new SqlCommand(insert, conn);

            cmd.Parameters.AddWithValue("@name", txtCustomerName.Text);
            cmd.Parameters.AddWithValue("@phone", txtCustomerPhone.Text);
            cmd.Parameters.AddWithValue("@address", txtCustomerAddress.Text);

            cmd.ExecuteNonQuery();
            MessageBox.Show("Inserted successfully");

            FillCustomerData();
            ClearData();
            conn.Close();
        }

        private void btnUpdateCustomer_Click(object sender, EventArgs e)
        {
            conn.Open();
            string update = "update customer set customerName=@name, phone=@phone, address=@address where customerId=@id";
            SqlCommand cmd = new SqlCommand(update, conn);

            cmd.Parameters.AddWithValue("@id", txtCustomerID.Text);
            cmd.Parameters.AddWithValue("@name", txtCustomerName.Text);
            cmd.Parameters.AddWithValue("@phone", txtCustomerPhone.Text);
            cmd.Parameters.AddWithValue("@address", txtCustomerAddress.Text);

            cmd.ExecuteNonQuery();
            MessageBox.Show("Updated successfully");

            FillCustomerData();
            ClearData();
            conn.Close();
        }

        private void btnDeleteCustomer_Click(object sender, EventArgs e)
        {
            conn.Open();
            string delete = "delete from customer where customerId=@id";
            SqlCommand cmd = new SqlCommand(delete, conn);
            cmd.Parameters.AddWithValue("@id", txtCustomerID.Text);

            cmd.ExecuteNonQuery();
            MessageBox.Show("Deleted successfully");

            FillCustomerData();
            ClearData();
            conn.Close();
        }

        private void dgvCustomer_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex >= 0)
            {
                DataGridViewRow row = dgvCustomer.Rows[e.RowIndex];
                txtCustomerID.Text = row.Cells["customerId"].Value.ToString();
                txtCustomerName.Text = row.Cells["customerName"].Value.ToString();
                txtCustomerPhone.Text = row.Cells["phone"].Value.ToString();
                txtCustomerAddress.Text = row.Cells["address"].Value.ToString();
            }
        }


        //supplier

        public void FillSupplierData()
        {
            string sql = "select * from supplier";
            DataTable tbl = new DataTable();
            SqlDataAdapter sqlDataAdapter = new SqlDataAdapter(sql, conn);
            sqlDataAdapter.Fill(tbl);
            dgvProduct.DataSource = tbl;
        }

        private void btnAddSupplier_Click(object sender, EventArgs e)
        {
            conn.Open();
            string insert = "insert into supplier values (@name, @phone, @address)";
            SqlCommand cmd = new SqlCommand(insert, conn);

            cmd.Parameters.AddWithValue("@name", txtSupplierName.Text);
            cmd.Parameters.AddWithValue("@phone", txtSupplierPhone.Text);
            cmd.Parameters.AddWithValue("@address", txtSupplierAddress.Text);

            cmd.ExecuteNonQuery();
            MessageBox.Show("Inserted successfully");

            FillCustomerData();
            ClearData();
            conn.Close();
        }

        private void btnUpdateSupplier_Click(object sender, EventArgs e)
        {
            conn.Open();
            string update = "update supplier set supplierName=@name, phone=@phone, address=@address where supplierId=@id";
            SqlCommand cmd = new SqlCommand(update, conn);

            cmd.Parameters.AddWithValue("@id", txtSupplierID.Text);
            cmd.Parameters.AddWithValue("@name", txtSupplierName.Text);
            cmd.Parameters.AddWithValue("@phone", txtSupplierPhone.Text);
            cmd.Parameters.AddWithValue("@address", txtSupplierAddress.Text);

            cmd.ExecuteNonQuery();
            MessageBox.Show("Updated successfully");

            FillCustomerData();
            ClearData();
            conn.Close();
        }

        private void btnDeleteSupplier_Click(object sender, EventArgs e)
        {
            conn.Open();
            string delete = "delete from supplier where supplierId=@id";
            SqlCommand cmd = new SqlCommand(delete, conn);
            cmd.Parameters.AddWithValue("@id", txtSupplierID.Text);

            cmd.ExecuteNonQuery();
            MessageBox.Show("Deleted successfully");

            FillCustomerData();
            ClearData();
            conn.Close();
        }


        //order

        private void GetPaymentMothod()
        {
            string sql = "select paymentMethodId, methodName from paymentmethod";
            SqlDataAdapter da = new SqlDataAdapter(sql, conn);
            DataTable dt = new DataTable();
            da.Fill(dt);

            cbPaymentMethod.DataSource = dt;
            cbPaymentMethod.DisplayMember = "methodName";
            cbPaymentMethod.ValueMember = "paymentMethodId";

        }

        private void GetProduct()
        {
            string sql = "select productId, productName, unitPrice from product";
            SqlDataAdapter da = new SqlDataAdapter(sql, conn);
            DataTable dt = new DataTable();
            da.Fill(dt);

            cbProduct.DataSource = dt;
            cbProduct.DisplayMember = "productName";
            cbProduct.ValueMember = "productId";
        }


        private void GetCustomer()
        {
            string sql = "select customerId, customerName from customer";
            SqlDataAdapter da = new SqlDataAdapter(sql, conn);
            DataTable dt = new DataTable();
            da.Fill(dt);

            cbCustomer.DataSource = dt;
            cbCustomer.DisplayMember = "customerName";
            cbCustomer.ValueMember = "customerId";
        }

        private void cbProduct_SelectedIndexChanged(object sender, EventArgs e)
        {
            DataRowView drv = cbProduct.SelectedItem as DataRowView;
            if (drv != null)
            {
                txtUnitPrice.Text = drv["unitPrice"].ToString();
            }
        }

        private void txtQuantity_TextChanged(object sender, EventArgs e)
        {
            if (int.TryParse(txtQuantity.Text, out int qty) &&
        decimal.TryParse(txtUnitPrice.Text, out decimal price))
            {
                txtSubTotal.Text = (qty * price).ToString();
            }
        }

        


        private void FillOrderData()
        {
            string sql = @"select o.orderId,c.customerId, c.customerName, e.employeeName,
                   o.orderDate,p.paymentMethodID,p.methodName, o.totalAmount
                   from paymentmethod p join [order] o on o.paymentMethodID=p.paymentMethodID
                   join customer c on o.customerId = c.customerId
                   join employee e on o.employeeId = e.employeeId";

            SqlDataAdapter da = new SqlDataAdapter(sql, conn);
            DataTable dt = new DataTable();
            da.Fill(dt);

            dgvOrder.DataSource = dt;
            dgvOrder.Columns["customerId"].Visible = false;
            dgvOrder.Columns["paymentMethodID"].Visible = false;
        }


        private void FillOrderDetailData(int orderId)
        {
            string sql = @"select od.productId, p.productName, od.quantity, 
                   od.unitPrice, od.quantity*od.unitPrice as Subtotal
                   from orderdetail od
                   join product p on od.productId = p.productId
                   where od.orderId = @id";

            SqlCommand cmd = new SqlCommand(sql, conn);
            cmd.Parameters.AddWithValue("@id", orderId);

            SqlDataAdapter da = new SqlDataAdapter(cmd);
            DataTable dt = new DataTable();
            da.Fill(dt);

            dgvOrderDetail.DataSource = dt;
        }

        private void dgvOrder_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            if(e.RowIndex >= 0)
    {
                
                    DataGridViewRow row = dgvOrder.Rows[e.RowIndex];
                    txtOrderID.Text = row.Cells["orderId"].Value.ToString();
                    cbCustomer.SelectedValue = row.Cells["customerID"].Value.ToString();
                    cbPaymentMethod.SelectedValue = row.Cells["paymentMethodID"].Value.ToString();
                    txtTotalAmount.Text = row.Cells["totalAmount"].Value.ToString();
                
                int orderId = Convert.ToInt32(dgvOrder.Rows[e.RowIndex].Cells["orderId"].Value);
                FillOrderDetailData(orderId);
            }
        }

        private void btnAddOrder_Click(object sender, EventArgs e)
        {
            conn.Open();
            string sql = "insert into [order] values (@cid, @eid, @date, @total)";

            SqlCommand cmd = new SqlCommand(sql, conn);

            cmd.Parameters.Add("@cid", SqlDbType.Int).Value = cbCustomer.SelectedValue;
            cmd.Parameters.Add("@eid", SqlDbType.Int).Value = Login.LoggedEmployeeId; // ✔ người đăng nhập
            cmd.Parameters.Add("@date", SqlDbType.Date).Value = DateTime.Now;         // ✔ hôm nay
            cmd.Parameters.Add("@total", SqlDbType.Decimal).Value = 0;                // tạm, khi thêm detail sẽ tính

            cmd.ExecuteNonQuery();
            conn.Close();

            MessageBox.Show("Inserted success");
            FillOrderData();
        }

        private void btnUpdateOrder_Click(object sender, EventArgs e)
        {
            conn.Open();
            string sql = "update [order] set customerId=@cid,  where orderId=@id";

            SqlCommand cmd = new SqlCommand(sql, conn);

            cmd.Parameters.Add("@id", SqlDbType.Int).Value = txtOrderID.Text;
            cmd.Parameters.Add("@cid", SqlDbType.Int).Value = cbCustomer.SelectedValue;
            //cmd.Parameters.Add("@date", SqlDbType.Date).Value = dtOrderDate.Value;

            cmd.ExecuteNonQuery();
            conn.Close();

            MessageBox.Show("Updated success");
            FillOrderData();
        }

        private void btnAddOrderDetail_Click(object sender, EventArgs e)
        {
            conn.Open();

            decimal subtotal = Convert.ToInt32(txtQuantity.Text) * Convert.ToDecimal(txtUnitPrice.Text);

            string sql = "insert into orderdetail values (@oid, @pid, @qty, @price)";
            SqlCommand cmd = new SqlCommand(sql, conn);

            cmd.Parameters.Add("@oid", SqlDbType.Int).Value = txtOrderID.Text;
            cmd.Parameters.Add("@pid", SqlDbType.Int).Value = cbProduct.SelectedValue.ToString();
            cmd.Parameters.Add("@qty", SqlDbType.Int).Value = txtQuantity.Text;
            cmd.Parameters.Add("@price", SqlDbType.Decimal).Value = txtUnitPrice.Text;
            

            cmd.ExecuteNonQuery();
            conn.Close();

            UpdateOrderTotal();

            FillOrderDetailData(Convert.ToInt32(txtOrderID.Text));
        }

        private void btnUpdateOrderDetail_Click(object sender, EventArgs e)
        {
            conn.Open();

            decimal subtotal = Convert.ToInt32(txtQuantity.Text) * Convert.ToDecimal(txtUnitPrice.Text);

            string sql = "update orderdetail set quantity=@qty, unitPrice=@price, subtotal=@sub where orderDetailId=@did";
            SqlCommand cmd = new SqlCommand(sql, conn);

            cmd.Parameters.Add("@did", SqlDbType.Int).Value = txtOrderDetailID.Text;
            cmd.Parameters.Add("@qty", SqlDbType.Int).Value = txtQuantity.Text;
            cmd.Parameters.Add("@price", SqlDbType.Decimal).Value = txtUnitPrice.Text;
            cmd.Parameters.Add("@sub", SqlDbType.Decimal).Value = subtotal;

            cmd.ExecuteNonQuery();
            conn.Close();

            UpdateOrderTotal();
            FillOrderDetailData(Convert.ToInt32(txtOrderID.Text));
        }

        private void btnDeleteOrderDetail_Click(object sender, EventArgs e)
        {
            conn.Open();

            string sql = "delete from orderdetail where orderDetailId=@id";
            SqlCommand cmd = new SqlCommand(sql, conn);
            cmd.Parameters.Add("@id", SqlDbType.Int).Value = txtOrderDetailID.Text;

            cmd.ExecuteNonQuery();
            conn.Close();

            UpdateOrderTotal();
            FillOrderDetailData(Convert.ToInt32(txtOrderID.Text));
        }

        public void UpdateOrderTotal()
        {
            conn.Open();

            string sql = "select sum(quantity * unitPrice) from orderdetail where orderId=@id";
            SqlCommand cmd = new SqlCommand(sql, conn);
            cmd.Parameters.Add("@id", SqlDbType.Int).Value = txtOrderID.Text;

            object result = cmd.ExecuteScalar();
            decimal total = (result == DBNull.Value) ? 0 : Convert.ToDecimal(result);

            string update = "update [order] set totalAmount=@total where orderId=@id";
            SqlCommand cmd2 = new SqlCommand(update, conn);
            cmd2.Parameters.Add("@total", SqlDbType.Decimal).Value = total;
            cmd2.Parameters.Add("@id", SqlDbType.Int).Value = txtOrderID.Text;
            cmd2.ExecuteNonQuery();

            conn.Close();
        }

        private void btnDeleteOrder_Click(object sender, EventArgs e)
        {
            if (MessageBox.Show("Delete this order?", "Question", MessageBoxButtons.YesNo) == DialogResult.Yes)
            {
                conn.Open();

                // xóa detail trước
                //string delDetail = "delete from orderdetail where orderId=@id";
                //SqlCommand cmd1 = new SqlCommand(delDetail, conn);
                //cmd1.Parameters.Add("@id", SqlDbType.Int).Value = txtOrderId.Text;
                //cmd1.ExecuteNonQuery();

                // xóa order
                string delOrder = "delete from [order] where orderId=@id";
                SqlCommand cmd2 = new SqlCommand(delOrder, conn);
                cmd2.Parameters.Add("@id", SqlDbType.Int).Value = txtOrderID.Text;
                cmd2.ExecuteNonQuery();

                conn.Close();
                MessageBox.Show("Deleted success");
                FillOrderData();
            }
        }

        private void btnExport_Click(object sender, EventArgs e)
        {
            try
            {
                if (dgvProduct.Rows.Count == 0)
                {
                    MessageBox.Show("No data available to export.", "Warning", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                SaveFileDialog saveFileDialog = new SaveFileDialog
                {
                    Filter = "Excel Files|*.xlsx",
                    Title = "Save Products Data",
                    FileName = "Products.xlsx"
                };

                if (saveFileDialog.ShowDialog() == DialogResult.OK)
                {
                    using (var workbook = new XLWorkbook())
                    {
                        var worksheet = workbook.Worksheets.Add("Products");
                        for (int i = 0; i < dgvProduct.Columns.Count; i++)
                        {
                            worksheet.Cell(1, i + 1).Value = dgvProduct.Columns[i].HeaderText;
                        }
                        for (int i = 0; i < dgvProduct.Rows.Count; i++)
                        {
                            for (int j = 0; j < dgvProduct.Columns.Count; j++)
                            {
                                worksheet.Cell(i + 2, j + 1).Value = dgvProduct.Rows[i].Cells[j].Value?.ToString();
                            }
                        }
                        workbook.SaveAs(saveFileDialog.FileName);
                    }
                    MessageBox.Show("Exported successfully!", "Success", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"An error occurred: {ex.Message}", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void btnSearchCategory_Click(object sender, EventArgs e)
        {
            string keyword = txtSearchCategory.Text.Trim();

            string sql = @"select * from category where categoryName like @key";

            SqlDataAdapter da = new SqlDataAdapter(sql, conn);
            da.SelectCommand.Parameters.AddWithValue("@key", "%" + keyword + "%");

            DataTable dt = new DataTable();
            da.Fill(dt);

            dgvCategory.DataSource = dt;
            
        }

        private void btnSearchProduct_Click(object sender, EventArgs e)
        {
            string keyword = txtSearchCategory.Text.Trim();

            string sql = @"select p.productId,p.productName,c.categoryId,c.categoryName,s.supplierId,s.supplierName,p.unitPrice,p.quantity 
from category c 
join product p on c.categoryId=p.categoryId 
join supplier s on p.supplierId=s.supplierId
where p.productName like @key or c.categoryName like @key or s.supplierName like @key";

            SqlDataAdapter da = new SqlDataAdapter(sql, conn);
            da.SelectCommand.Parameters.AddWithValue("@key", "%" + keyword + "%");

            DataTable dt = new DataTable();
            da.Fill(dt);

            dgvCategory.DataSource = dt;
            dgvProduct.Columns["categoryId"].Visible = false;
            dgvProduct.Columns["SupplierID"].Visible = false;
        }

        private void btnSearchSupplier_Click(object sender, EventArgs e)
        {
            string keyword = txtSearchCategory.Text.Trim();

            string sql = @"select * from supplier where supplierName like @key or phone like @key or address like @key";

            SqlDataAdapter da = new SqlDataAdapter(sql, conn);
            da.SelectCommand.Parameters.AddWithValue("@key", "%" + keyword + "%");

            DataTable dt = new DataTable();
            da.Fill(dt);

            dgvCategory.DataSource = dt;

        }

        private void btnSearchEmployee_Click(object sender, EventArgs e)
        {
            string keyword = txtSearchCategory.Text.Trim();

            string sql = @"select * from employee where employeeName like @key";

            SqlDataAdapter da = new SqlDataAdapter(sql, conn);
            da.SelectCommand.Parameters.AddWithValue("@key", "%" + keyword + "%");

            DataTable dt = new DataTable();
            da.Fill(dt);

            dgvCategory.DataSource = dt;
        }

        private void btnSearchCustomer_Click(object sender, EventArgs e)
        {
            string keyword = txtSearchCategory.Text.Trim();

            string sql = @"select * from customer where customerName like @key or phone like @key or address like @key";

            SqlDataAdapter da = new SqlDataAdapter(sql, conn);
            da.SelectCommand.Parameters.AddWithValue("@key", "%" + keyword + "%");

            DataTable dt = new DataTable();
            da.Fill(dt);

            dgvCategory.DataSource = dt;
        }

        private void btnSearchOrder_Click(object sender, EventArgs e)
        {
            



            string keyword = txtSearchCategory.Text.Trim();

            string sql = @"select o.orderId,c.customerId, c.customerName, e.employeeName,
                   o.orderDate,p.paymentMethodID,p.methodName, o.totalAmount
                   from paymentmethod p join[order] o on o.paymentMethodID = p.paymentMethodID
                   join customer c on o.customerId = c.customerId
                   join employee e on o.employeeId = e.employeeId
                    where c.customerName like @key or e.employeeName like @key";

            SqlDataAdapter da = new SqlDataAdapter(sql, conn);
            da.SelectCommand.Parameters.AddWithValue("@key", "%" + keyword + "%");

            DataTable dt = new DataTable();
            da.Fill(dt);

            dgvCategory.DataSource = dt;
            dgvOrder.Columns["customerId"].Visible = false;
            dgvOrder.Columns["paymentMethodID"].Visible = false;
        }
    }
}

