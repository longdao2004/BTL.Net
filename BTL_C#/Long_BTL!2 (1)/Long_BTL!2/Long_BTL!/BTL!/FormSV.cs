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
using Microsoft.Office.Interop.Word;
using System.Reflection;
using Application = Microsoft.Office.Interop.Word.Application;

namespace BTL_
{
    public partial class FormSV : Form
    {
        string strCon = @"Data Source=LONG\LONG9NGON;Initial Catalog=QuanLySinhVien;Integrated Security=True";
        public FormSV()
        {
            InitializeComponent();
        }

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
            string query = "select * from SinhVien";

            adapter = new SqlDataAdapter(query, sqlCon);
            SqlCommandBuilder builder = new SqlCommandBuilder(adapter);
            ds = new DataSet();
            adapter.Fill(ds, "SinhVien");
            dgvSinhVien.DataSource = ds.Tables["SinhVien"];
        }

        //Ham them sinh vien
        private void TimKiemSinhVien(string ma)
        {
            string query = "select * from Diem where MaSinhVien = '" + ma + "'";

            adapter = new SqlDataAdapter(query, sqlCon);
            ds = new DataSet();
            adapter.Fill(ds, "tblTkSV");
            dgvSinhVien.DataSource = ds.Tables["tblTkSV"];
        }
        // ham xoa du lieu
        private void XoaDuLieu()
        {
            txtMSV.Clear();
            txtHoTen.Clear();
            txtDiaChi.Clear();
            txtMaLop.Clear();
        }

        // ham them sinh vien
        private void ThemSinhVien()
        {
                MoKetNoi();

                DataRow row = ds.Tables["SinhVien"].NewRow();
                row["MaSinhVien"] = txtMSV.Text.Trim();
                row["HoTen"] = txtHoTen.Text.Trim();
                row["NgaySinh"] = dtpNgaySinh.Value.Year + "-" + dtpNgaySinh.Value.Month + "-" + dtpNgaySinh.Value.Day;
                if (cbGioiTinh.SelectedIndex == 0) row["GioiTinh"] = "Nam";
                else if (cbGioiTinh.SelectedIndex == 1) row["GioiTinh"] = "Nữ";
                row["DiaChi"] = txtDiaChi.Text.Trim();
                row["DienThoai"] = txtDienThoai.Text.Trim();
                row["MaLop"] = txtMaLop.Text.Trim();

                ds.Tables["SinhVien"].Rows.Add(row);

                int kq = adapter.Update(ds.Tables["SinhVien"]);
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
        }

        // ham chinh sua sinh vien

        private void CapNhatTTSinhVien()
        {
            if (vt == -1) return;
            MoKetNoi();

            DataRow row = ds.Tables["SinhVien"].Rows[vt];
            row["MaSinhVien"] = txtMSV.Text.Trim();
            row["HoTen"] = txtHoTen.Text.Trim();
            row["NgaySinh"] = dtpNgaySinh.Value.Year + "-" + dtpNgaySinh.Value.Month + "-" + dtpNgaySinh.Value.Day;
            if (cbGioiTinh.SelectedIndex == 0) row["GioiTinh"] = "Nam";
            else if (cbGioiTinh.SelectedIndex == 1) row["GioiTinh"] = "Nữ";
            row["DiaChi"] = txtDiaChi.Text.Trim();
            row["DienThoai"] = txtDienThoai.Text.Trim();
            row["MaLop"] = txtMaLop.Text.Trim();


            int kq = adapter.Update(ds.Tables["SinhVien"]);
            if (kq > 0)
            {
                MessageBox.Show("Cập nhật sinh viên thành công!");
                HienThiDSSinhVien();
            }
            else
            {
                MessageBox.Show("Cập nhật sinh viên không thành công!");
            }
            XoaDuLieu();
            btnXoa.Enabled = true;
            btnCapNhat.Enabled = true;
            btnThem.Enabled = true;
        }

        // Ham xoa sinh vien
        private void XoaSinhvien()
        {
            
                if (vt == -1) return;
                MoKetNoi();
                DataRow row = ds.Tables["SinhVien"].Rows[vt];
                row.Delete();
                int kq = adapter.Update(ds.Tables["SinhVien"]);
                if (kq > 0)
                {
                    MessageBox.Show("Xóa sinh viên thành công!");
                    HienThiDSSinhVien();
                }
                else
                {
                    MessageBox.Show("Xóa sinh viên không thành công!");
                }
            XoaDuLieu();
            btnXoa.Enabled = true;
            btnCapNhat.Enabled = true;
            btnThem.Enabled = true;
        }

        private void btnBaoCao_Click(object sender, EventArgs e)
        {
            BaoCaoTuDTGV();
        }

        // ham bao cao
        private void BaoCaoTuDTGV()
        {
            // Kiểm tra nếu DataGridView không có dữ liệu
            if (dgvSinhVien.Rows.Count == 0)
            {
                MessageBox.Show("Không có dữ liệu!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            using (var saveFileDialog = new SaveFileDialog())
            {
                saveFileDialog.Filter = "Word Documents|*.docx";
                saveFileDialog.Title = "Lưu file Word";

                if (saveFileDialog.ShowDialog() == DialogResult.OK)
                {
                    var wordApp = new Application();
                    var document = wordApp.Documents.Add();
                    var paragraph = document.Content.Paragraphs.Add();
                    var table = document.Tables.Add(paragraph.Range, dgvSinhVien.Rows.Count + 1, dgvSinhVien.Columns.Count);
                    table.Borders.Enable = 1;

                    for (int i = 0; i < dgvSinhVien.Columns.Count; i++)
                    {
                        table.Cell(1, i + 1).Range.Text = dgvSinhVien.Columns[i].HeaderText;
                        table.Cell(1, i + 1).Range.Bold = 1;
                        table.Cell(1, i + 1).Range.Font.Name = "Arial";
                    }

                    for (int i = 0; i < dgvSinhVien.Rows.Count; i++)
                    {
                        for (int j = 0; j < dgvSinhVien.Columns.Count; j++)
                        {
                            if (dgvSinhVien.Rows[i].Cells[j].Value != null)
                            {
                                table.Cell(i + 2, j + 1).Range.Text = dgvSinhVien.Rows[i].Cells[j].Value.ToString();
                            }
                        }
                    }

                    document.SaveAs2(saveFileDialog.FileName);
                    MessageBox.Show("Xuất file Word thành công!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);

                    document.Close();
                    wordApp.Quit();
                }
            }
        }

        private void FormSV_Load(object sender, EventArgs e)
        {
            HienThiDSSinhVien();

            cbGioiTinh.Items.Add("Nam");
            cbGioiTinh.Items.Add("Nữ");
            cbGioiTinh.SelectedIndex = 0;

            btnThem.Enabled = true;
            btnCapNhat.Enabled = true;
            btnXoa.Enabled = true;
        }

        private void btnThoat_Click(object sender, EventArgs e)
        {
            DialogResult result = MessageBox.Show("Bạn có muốn thoát hay không?", "Hộp thoại", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            if (result == DialogResult.Yes)
                Close();
        }

        int vt = -1;
        private void dgvSinhVien_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            
        }

        private void btnCapNhat_Click(object sender, EventArgs e)
        {
            CapNhatTTSinhVien();     
            btnCapNhat.Enabled = true;
        }

        private void btnThem_Click(object sender, EventArgs e)
        {
            ThemSinhVien();
            btnThem.Enabled = true;
        }

        private void btnXoa_Click(object sender, EventArgs e)
        {
            if (vt == -1) return;
            DialogResult result = MessageBox.Show("Bạn xác định xóa sinh viên này hay không?", "Hộp thoại", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
            if (result == DialogResult.Yes)
            {
                XoaSinhvien();
            }
            else
            {
                btnXoa.Enabled = false;
            }
        }

        private void dgvSinhVien_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            vt = e.RowIndex;
            if (vt == -1) return;

            DataRow row = ds.Tables["SinhVien"].Rows[vt];
            txtMSV.Text = row["MaSinhVien"].ToString().Trim();
            txtHoTen.Text = row["HoTen"].ToString().Trim();
            if (row["GioiTinh"].ToString().Trim() == "Nam") cbGioiTinh.SelectedIndex = 0;
            else cbGioiTinh.SelectedIndex = 1;
            string[] a = row["NgaySinh"].ToString().Trim().Split(' ');
            string[] b = a[0].Split('/');
            dtpNgaySinh.Value = new DateTime(int.Parse(b[2]), int.Parse(b[0]), int.Parse(b[1]));
            txtDiaChi.Text = row["DiaChi"].ToString().Trim();
            txtDienThoai.Text = row["DienThoai"].ToString().Trim();
            txtMaLop.Text = row["MaLop"].ToString().Trim();

            btnXoa.Enabled = true;
            btnCapNhat.Enabled = true;
            btnThem.Enabled = true;
        }

        private void btnTkSV_Click(object sender, EventArgs e)
        {
            string ma = txtTkSV.Text.Trim();

            if (ma != "") TimKiemSinhVien(ma);
            else
            {
                MessageBox.Show("Bạn chưa nhập dữ liệu cần tìm!");
                txtTkSV.Focus();
            }
        }
    }
}
