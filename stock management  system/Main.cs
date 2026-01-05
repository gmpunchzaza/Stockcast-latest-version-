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

namespace stock_management__system
{
    public partial class Main : Form
    {
        private Timer timer;
        private DataTable dtProducts;
        private DataTable dtSuppliers;
        connectclass con = new connectclass();

        public Main()
        {
            InitializeComponent();
            UserControl1 userControl1 = new UserControl1();
            this.Controls.Add(userControl1);
            userControl1.Visible = false;
            UserControl2 userControl2 = new UserControl2();
            this.Controls.Add(userControl2);
            datausercontrol datausercontrol = new datausercontrol();
            this.Controls.Add(datausercontrol);
            datausercontrol.Visible = false;
            userControl2.Visible = false;
            addpnl.Visible = false;
            storagepnl.Visible = true;
            tranpnl.Visible = false;
            datapnl.Visible = false;
            maskedTextBox1.Text = DateTime.Now.ToString("MM/dd/yyyy");
            maskedTextBox2.Text = DateTime.Now.ToString("HH:mm");
        }

        private void Form2_Load(object sender, EventArgs e)
        {
            this.productsTableAdapter1.Fill(this.stockDataSet2.Products);
            LoadProductsComboBox(); 
            userControl11.Show();
            userControl11.BringToFront();
            userControl21.Hide();
            userControl11.loadjoineddata1();
            datausercontrol1.Hide();
        }

        private void LoadProductsComboBox()
        {
            try
            {
                con.Connect();
                SqlDataAdapter sda = new SqlDataAdapter(
                    "SELECT DISTINCT p.Productid, p.Productname, s.suppliername, s.supplierid " +
                    "FROM Products p LEFT JOIN Suppliers s ON p.supplierid = s.supplierid " +
                    "ORDER BY p.productname ASC", connectclass.con);
                dtProducts = new DataTable();
                sda.Fill(dtProducts);

                prodcombo.DataSource = dtProducts;
                prodcombo.DisplayMember = "Productname";
                prodcombo.ValueMember = "Productid";
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error loading products: " + ex.Message);
            }
        }

        
        private void loadjoineddata()
        {
            try
            {
                con.Connect();
                SqlDataAdapter sda = new SqlDataAdapter(
                    "SELECT TOP 250 t.Date, t.Time, p.Productname AS Product, " +
                    "c.CategoryName AS Category, s.SupplierName AS Supplier, " +
                    "t.Quantity AS Qty, p.Price, p.Cost AS Cost, " +
                    "p.UnitOfMeasure AS Unit, t.Type, t.Total " +
                    "FROM Transactions t " +
                    "INNER JOIN Products p ON t.ProductID = p.ProductID " +
                    "INNER JOIN Categories c ON p.CategoryID = c.CategoryID " +
                    "INNER JOIN Suppliers s ON p.SupplierID = s.SupplierID " +
                    "ORDER BY t.date DESC, t.time DESC", connectclass.con);

                DataTable dt = new DataTable();
                sda.Fill(dt);
                dataGridView1.DataSource = dt;
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error loading transactions: " + ex.Message);
            }
        }

        private void insertbtn_Click(object sender, EventArgs e)
        {
            
            if (string.IsNullOrWhiteSpace(comboBox1.Text) ||
                string.IsNullOrWhiteSpace(maskedTextBox1.Text) ||
                string.IsNullOrWhiteSpace(prodcombo.Text) ||
                string.IsNullOrWhiteSpace(textBox5.Text) ||
                string.IsNullOrWhiteSpace(maskedTextBox2.Text))
            {
                MessageBox.Show("Please fill all the fields");
                return;
            }

            
            if (!int.TryParse(textBox5.Text, out int quantity) || quantity <= 0)
            {
                MessageBox.Show("Please enter a valid quantity");
                return;
            }

            try
            {
                con.Connect();

                int productId = Convert.ToInt32(prodcombo.SelectedValue);
                string transactionType = comboBox1.Text;

                if (transactionType == "Sale")
                {
                    ProcessSaleTransaction(connectclass.con, productId, quantity);
                }
                else if (transactionType == "Purchase")
                {
                    ProcessPurchaseTransaction(connectclass.con, productId, quantity);
                }

                MessageBox.Show("Transaction Added Successfully");

                
                if (tranpnl.Visible)
                {
                    loadjoineddata();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error processing transaction: " + ex.Message);
            }
        }

        private void ProcessSaleTransaction(SqlConnection connection, int productId, int quantity)
        {
            
            string query = @"
                SELECT p.Price, ISNULL(s.QtyinStock, 0) AS QtyinStock 
                FROM Products p 
                LEFT JOIN Stock s ON p.ProductID = s.ProductID 
                WHERE p.ProductID = @ProductID";

            int price = 0;
            int currentStock = 0;

            using (SqlCommand cmd = new SqlCommand(query, connection))
            {
                cmd.Parameters.AddWithValue("@ProductID", productId);
                using (SqlDataReader reader = cmd.ExecuteReader())
                {
                    if (reader.Read())
                    {
                        price = Convert.ToInt32(reader["Price"]);
                        currentStock = Convert.ToInt32(reader["QtyinStock"]);
                    }
                }
            }

            
            if (currentStock < quantity)
            {
                throw new Exception($"Insufficient stock. Available: {currentStock}, Required: {quantity}");
            }

            int totalPrice = quantity * price;
            int newStock = currentStock - quantity;

            
            using (SqlCommand cmd = new SqlCommand())
            {
                cmd.Connection = connection;
                cmd.CommandText = @"
                    INSERT INTO Transactions (Productid, Date, Type, Quantity, Total, Time) 
                    VALUES (@Productid, @Date, @Type, @Quantity, @Total, @Time);
                    
                    UPDATE Stock 
                    SET QtyinStock = @QtyinStock 
                    WHERE Productid = @Productid;";

                cmd.Parameters.AddWithValue("@Productid", productId);
                cmd.Parameters.AddWithValue("@Date", maskedTextBox1.Text);
                cmd.Parameters.AddWithValue("@Type", "Sale");
                cmd.Parameters.AddWithValue("@Quantity", quantity);
                cmd.Parameters.AddWithValue("@Total", totalPrice);
                cmd.Parameters.AddWithValue("@Time", maskedTextBox2.Text);
                cmd.Parameters.AddWithValue("@QtyinStock", newStock);

                cmd.ExecuteNonQuery();
            }
        }

        private void ProcessPurchaseTransaction(SqlConnection connection, int productId, int quantity)
        {
            
            string query = @"
                SELECT p.Cost, ISNULL(s.QtyinStock, 0) AS QtyinStock 
                FROM Products p 
                LEFT JOIN Stock s ON p.ProductID = s.ProductID 
                WHERE p.ProductID = @ProductID";

            int cost = 0;
            int currentStock = 0;

            using (SqlCommand cmd = new SqlCommand(query, connection))
            {
                cmd.Parameters.AddWithValue("@ProductID", productId);
                using (SqlDataReader reader = cmd.ExecuteReader())
                {
                    if (reader.Read())
                    {
                        cost = Convert.ToInt32(reader["Cost"]);
                        currentStock = Convert.ToInt32(reader["QtyinStock"]);
                    }
                }
            }

            int totalCost = quantity * cost;
            int newStock = currentStock + quantity;

            using (SqlCommand cmd = new SqlCommand())
            {
                cmd.Connection = connection;
                cmd.CommandText = @"
                    INSERT INTO Transactions (Productid, Date, Type, Quantity, Total, Time) 
                    VALUES (@Productid, @Date, @Type, @Quantity, @Total, @Time);
                    
                    UPDATE Stock 
                    SET QtyinStock = @QtyinStock 
                    WHERE Productid = @Productid;";

                cmd.Parameters.AddWithValue("@Productid", productId);
                cmd.Parameters.AddWithValue("@Date", maskedTextBox1.Text);
                cmd.Parameters.AddWithValue("@Type", "Purchase");
                cmd.Parameters.AddWithValue("@Quantity", quantity);
                cmd.Parameters.AddWithValue("@Total", totalCost);
                cmd.Parameters.AddWithValue("@Time", maskedTextBox2.Text);
                cmd.Parameters.AddWithValue("@QtyinStock", newStock);

                cmd.ExecuteNonQuery();
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            userControl11.Hide();
            userControl21.Hide();
            userControl21.BringToFront();
            datausercontrol1.Hide();
            tranpnl.Visible = true;
            addpnl.Visible = false;
            storagepnl.Visible = false;
            datapnl.Visible = false;

            loadjoineddata();
            maskedTextBox1.Text = DateTime.Now.ToString("MM/dd/yyyy");
            maskedTextBox2.Text = DateTime.Now.ToString("HH:mm");
        }

        private void button2_Click(object sender, EventArgs e)
        {
            userControl11.BringToFront();
            userControl11.Show();
            userControl11.loadjoineddata1();
            userControl21.Hide();
            storagepnl.Visible = true;
            tranpnl.Visible = false;
            addpnl.Visible = false;
            datapnl.Visible = false;
        }

        private void Supplierbtn_Click(object sender, EventArgs e)
        {
            userControl11.Hide();
            userControl21.BringToFront();
            userControl21.Show();
            addpnl.Visible = true;
            storagepnl.Visible = false;
            tranpnl.Visible = false;
            datapnl.Visible = false;
        }

        private void databtn_Click(object sender, EventArgs e)
        {
            datausercontrol1.BringToFront();
            datausercontrol1.Show();
            datapnl.Visible = true;
            storagepnl.Visible = false;
            tranpnl.Visible = false;
            addpnl.Visible = false;
            userControl11.Hide();
            userControl21.Hide();
            datausercontrol1.Loaddata();
            datausercontrol1.LoadYearsIntoComboBox();
        }

        
        private void dataGridView1_CellContentClick(object sender, DataGridViewCellEventArgs e) { }
        private void dataGridView1_CellContentClick_1(object sender, DataGridViewCellEventArgs e) { }
        private void flowLayoutPanel1_Paint(object sender, PaintEventArgs e) { }
        private void textBox3_TextChanged(object sender, EventArgs e) { }
        private void textBox7_TextChanged(object sender, EventArgs e) { }
        private void textBox8_TextChanged(object sender, EventArgs e) { }
        private void textBox2_TextChanged(object sender, EventArgs e) { }
        private void textBox6_TextChanged(object sender, EventArgs e) { }
        private void textBox5_TextChanged(object sender, EventArgs e) { }
        private void textBox3_TextChanged_1(object sender, EventArgs e) { }
        private void maskedTextBox1_MaskInputRejected(object sender, MaskInputRejectedEventArgs e) { }
        private void comboBox2_SelectedIndexChanged(object sender, EventArgs e) { }
        private void label4_Click(object sender, EventArgs e) { }
        private void customPanel1_Paint(object sender, PaintEventArgs e) { }
        private void label2_Click(object sender, EventArgs e) { }
        private void comboBox1_SelectedIndexChanged(object sender, EventArgs e) { }
        private void label5_Click(object sender, EventArgs e) { }
        private void pictureBox4_Click(object sender, EventArgs e) { }
        private void pictureBox5_Click(object sender, EventArgs e) { }
        private void customPanel2_Paint(object sender, PaintEventArgs e) { }
        private void panel2_Paint(object sender, PaintEventArgs e) { }
        private void panel3_Paint(object sender, EventArgs e) { }
        private void htmlPanel1_Click(object sender, EventArgs e) { }
        private void homebtn_Click(object sender, EventArgs e) { }
        private void tranpnl_Paint(object sender, PaintEventArgs e) { }
        private void datausercontrol1_Load(object sender, EventArgs e) { }
        private void elementHost1_ChildChanged(object sender, System.Windows.Forms.Integration.ChildChangedEventArgs e) { }
        private void supcombox_SelectedIndexChanged(object sender, EventArgs e) { }
    }
}