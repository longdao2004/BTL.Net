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
using System.Data.SqlClient;

namespace T_
{
    public partial class FormSV : Form
    {
        public FormSV()
        {
            InitializeComponent();
        }

        // chuoi ket noi
        string strCon = @"Data Source=VIVY;Initial Catalog=QuanLySinhVien;Integrated Security=True;TrustServerCertificate=True";

        // doi tuong ket noi
        SqlConnection sqlCon = null;

        SqlDataAdapter adapter = null;
        DataSet ds = null;

        // ham mo ket noi
        private void MoKetNoi()
        {
            if (sqlCon == null) sqlCon = new SqlConnection(strCon);
            if (sqlCon.State == ConnectionState.Closed) sqlCon.Open();
        }

        // ham hien thi danh sach sinh vien
        private void HienThiDSSinhVien()
        {
            MoKetNoi();

            // lenh truy van
            string query = "select * from tblSinhVien";

            adapter = new SqlDataAdapter(query, sqlCon);
            SqlCommandBuilder builder = new SqlCommandBuilder(adapter);
            ds = new DataSet();
            adapter.Fill(ds, "tblSinhVien");
            dgvSinhVien.DataSource = ds.Tables["tblSinhVien"];
        }

        // ham xoa du lieu
        private void XoaDuLieu()
        {
            txtMSV.Clear();
            txtHoTen.Clear();
            txtDiaChi.Clear();
            txtMaLop.Clear();
        }



        private void ThemSinhVien()
        {
            try
            {
                MoKetNoi();

                DataRow row = ds.Tables["tblSinhVien"].NewRow();
                row[""] = txtma.Text.Trim();
                row["TenSV"] = txtTen.Text.Trim();
                if (cbGioiTinh.SelectedIndex == 0) row["GioiTinh"] = "Nam";
                else if (cbGioiTinh.SelectedIndex == 1) row["GioiTinh"] = "Nữ";
                row["NgaySinh"] = dtpNgaySinh.Value.Year + "-" + dtpNgaySinh.Value.Month + "-" + dtpNgaySinh.Value.Day;
                row["QueQuan"] = txtQueQuan.Text.Trim();
                row["MaLop"] = txtMaLop.Text.Trim();

                ds.Tables["tblSinhVien"].Rows.Add(row);

                int kq = adapter.Update(ds.Tables["tblSinhVien"]);
                if (kq > 0)
                {
                    MessageBox.Show("Thêm sinh viên thành công!");
                    HienThiDSSinhVien();
                }
                else
                {
                    MessageBox.Show("Thêm sinh viên không thành công!");
                }
                XoaDuLieu();
                gbTTCT.Enabled = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi ở đây nè " + ex);
            }
        }


        private void btnBaoCao_Click(object sender, EventArgs e)
        {
            
        }

        private void FormSV_Load(object sender, EventArgs e)
        {
            HienThiDSSinhVien();
        }

        private void btnThoat_Click(object sender, EventArgs e)
        {
            DialogResult result = MessageBox.Show("Bạn có muốn thoát hay không?", "Hộp thoại", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            if (result == DialogResult.Yes)

                Close();
        }
    }
}
