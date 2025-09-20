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

namespace BTL_
{
    public partial class FormDangNhap : Form
    {
        string strCon = @"Data Source=LONG\LONG9NGON;Initial Catalog=QuanLySinhVien;Integrated Security=True";
        public FormDangNhap()
        {
            InitializeComponent();
        }

        private void btnDangNhap_Click(object sender, EventArgs e)
        {
            // lay gia tri tu textBox
            string tenTaiKhoan = txtTaiKhoan.Text.Trim();
            string matKhau = txtMatKhau.Text.Trim();

            // xac dinh vai tro radiobtn
            string quyen = "";
            if (rbQTV.Checked)
            {
                quyen = "1";
            }
            else if (rbGiangVien.Checked)
            {
                quyen = "2";
            }
            else if (rbSinhVien.Checked) {
                quyen = "3";
            }

            // ket noi va thuc hien truy van
            using (SqlConnection myCon = new SqlConnection(strCon))
            {
                string query = "select Quyen from TaiKhoan where TenTaiKhoan = @TenTaiKhoan and MatKhau = @MatKhau and Quyen = @Quyen";

                using (SqlCommand cmd = new SqlCommand(query, myCon))
                {
                    cmd.Parameters.AddWithValue("@TenTaiKhoan", tenTaiKhoan);
                    cmd.Parameters.AddWithValue("@MatKhau", matKhau);
                    cmd.Parameters.AddWithValue("@Quyen", int.Parse(quyen));

                    try
                    {
                        myCon.Open();
                        var result = cmd.ExecuteScalar();

                        if (result != null)
                        {
                            MessageBox.Show("Đăng nhập thành công với vai trò: " + quyen);

                            if (quyen == "1")
                            {
                                FormMain formMain = new FormMain();
                                formMain.Show();
                            }
                            else if (quyen == "2")
                            {
                                
                                FormDiem formDiem = new FormDiem();
                                formDiem.Show();
                            }
                            else if (quyen == "3")
                            {
                                FormDiemSV formDiemSV = new FormDiemSV();
                                formDiemSV.Show();
                            }
                            this.Hide();
                        }
                        else
                        {
                            MessageBox.Show("Tên đăng nhập, mật khẩu hoặc vai trò không đúng.");
                        }
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show("Lỗi kết nối: " + ex.Message);
                    }
                }
            }
        }

        private void btnThoat_Click(object sender, EventArgs e)
        {
            DialogResult result = MessageBox.Show("Bạn có muốn thoát hay không?", "Hộp thoại", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            if (result == DialogResult.Yes)
                Close();
        }

        private void cbHienMK_CheckedChanged(object sender, EventArgs e)
        {
            if (cbHienMK.Checked)
            {
                txtMatKhau.PasswordChar = '\0';
            }
            else
            {
                txtMatKhau.PasswordChar = '*';
            }
        }
    }
}
