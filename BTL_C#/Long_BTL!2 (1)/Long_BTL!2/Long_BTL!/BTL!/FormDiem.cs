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
    public partial class FormDiem : Form
    {
        //Chuoi ket noi
        string strCon = @"Data Source=LONG\LONG9NGON;Initial Catalog=QuanLySinhVien;Integrated Security=True";
        public FormDiem()
        {
            InitializeComponent();
        }

        
        

        SqlConnection sqlCon = null;

        SqlDataAdapter adapter = null;
        DataSet ds = null;

        // ham mo ket noi
        private void MoKetNoi()
        {
            if (sqlCon == null) sqlCon = new SqlConnection(strCon);
            if (sqlCon.State == ConnectionState.Closed) sqlCon.Open();
        }

        //Ham hien danh sach diem
        private void HienThiDanhSachDiem()
        {
            MoKetNoi();

            string querry = "select * from Diem";

            adapter = new SqlDataAdapter(querry, sqlCon);
            SqlCommandBuilder builder = new SqlCommandBuilder(adapter);
            ds = new DataSet();
            adapter.Fill(ds, "Diem");
            dgvDiem.DataSource = ds.Tables["Diem"];
        }

        //Ham tim kiem sinh vien
        private void TimKiemSinhVien(string ma)
        {
            string query = "select * from Diem where MaSinhVien = '" + ma + "'";

            adapter = new SqlDataAdapter(query, sqlCon);
            ds = new DataSet();
            adapter.Fill(ds, "tblTkSV");
            dgvDiem.DataSource = ds.Tables["tblTkSV"];
        }

        //Ham them diem
        private void ThemDiem()
        {
            MoKetNoi();

            DataRow row = ds.Tables["Diem"].NewRow();
            row["MaSinhVien"] = txtMaSV.Text.Trim();
            row["MaMonHoc"] = txtMaMH.Text.Trim();
            row["TenMonHoc"] = txtTenMH.Text.Trim();
            row["DiemChuyenCan"] = txtDiemChuyenCan.Text.Trim();
            row["DiemGiuaKy"] = txtDiemGiuaKy.Text.Trim();
            row["DiemCuoiKy"] = txtDiemCuoiKy.Text.Trim();
            row["DiemTongKet"] = txtDiemTongKet.Text.Trim();

            ds.Tables["Diem"].Rows.Add(row);
            int kq = adapter.Update(ds.Tables["Diem"]);
            if (kq > 0)
            {
                MessageBox.Show("Thêm điểm thành công");
                HienThiDanhSachDiem();
            }
            else
            {
                MessageBox.Show("Thêm điểm thất bại");
            }
            XoaDuLieu();
        }

        //Ham xoa du lieu
        private void XoaDuLieu()
        {
            txtMaMH.Clear();
            txtMaSV.Clear();
            txtTenMH.Clear();
            txtDiemChuyenCan.Clear();
            txtDiemGiuaKy.Clear();
            txtDiemCuoiKy.Clear();
            txtDiemTongKet.Clear();
        }

        //Ham chinh sua diem
        private void ChinhSuaDiem()
        {
            if (vt == -1) return;
            MoKetNoi();

            DataRow row = ds.Tables["Diem"].Rows[vt];
            row.BeginEdit();
            row["MaSinhVien"] = txtMaSV.Text.Trim();
            row["MaMonHoc"] = txtMaMH.Text.Trim();
            row["TenMonHoc"] = txtTenMH.Text.Trim();
            row["DiemChuyenCan"] = txtDiemChuyenCan.Text.Trim();
            row["DiemGiuaKy"] = txtDiemGiuaKy.Text.Trim();
            row["DiemCuoiKy"] = txtDiemCuoiKy.Text.Trim();
            row["DiemTongKet"] = txtDiemTongKet.Text.Trim();
            row.EndEdit();

            int kq = adapter.Update(ds.Tables["Diem"]);
            if (kq > 0)
            {
                MessageBox.Show("Cập nhật điểm thành công");
                HienThiDanhSachDiem();
            }
            else
            {
                MessageBox.Show("Cập nhật điểm thất bại");
            }
            XoaDuLieu();
            btnXoa.Enabled = false;
            btnCapNhat.Enabled = true;
            btnThem.Enabled = false;
        }

        //Ham xoa diem
        private void XoaDiem()
        {
            if (vt == -1) return;
            MoKetNoi();

            DataRow row = ds.Tables["Diem"].Rows[vt];
            row.Delete();
            int kq = adapter.Update(ds.Tables["Diem"]);
            if (kq > 0)
            {
                MessageBox.Show("Xóa điểm thành công");
                HienThiDanhSachDiem();
            }
            else
            {
                MessageBox.Show("Xóa điểm thất bại");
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
            if (dgvDiem.Rows.Count == 0)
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
                    var table = document.Tables.Add(paragraph.Range, dgvDiem.Rows.Count + 1, dgvDiem.Columns.Count);
                    table.Borders.Enable = 1;

                    for (int i = 0; i < dgvDiem.Columns.Count; i++)
                    {
                        table.Cell(1, i + 1).Range.Text = dgvDiem.Columns[i].HeaderText;
                        table.Cell(1, i + 1).Range.Bold = 1;
                        table.Cell(1, i + 1).Range.Font.Name = "Arial";
                    }

                    for (int i = 0; i < dgvDiem.Rows.Count; i++)
                    {
                        for (int j = 0; j < dgvDiem.Columns.Count; j++)
                        {
                            if (dgvDiem.Rows[i].Cells[j].Value != null)
                            {
                                table.Cell(i + 2, j + 1).Range.Text = dgvDiem.Rows[i].Cells[j].Value.ToString();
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

        private void FormGv_Load(object sender, EventArgs e)
        {
            HienThiDanhSachDiem();

            btnXoa.Enabled = false;
            btnCapNhat.Enabled = true;
            btnThem.Enabled = false;
        }

        int vt = -1;
        private void dgvDiem_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            vt = e.RowIndex;
            if (vt == -1) return;

            DataRow row = ds.Tables["Diem"].Rows[vt];
            txtMaSV.Text = row["MaSinhVien"].ToString().Trim();
            txtMaMH.Text = row["MaMonHoc"].ToString().Trim();
            txtTenMH.Text = row["TenMonHoc"].ToString().Trim();
            txtDiemChuyenCan.Text = row["DiemChuyenCan"].ToString().Trim();
            txtDiemGiuaKy.Text = row["DiemGiuaKy"].ToString().Trim();
            txtDiemCuoiKy.Text = row["DiemCuoiKy"].ToString().Trim();
            txtDiemTongKet.Text = row["DiemTongKet"].ToString().Trim();

            btnXoa.Enabled = false;
            btnCapNhat.Enabled = true;
            btnThem.Enabled = false;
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

        private void btnThem_Click(object sender, EventArgs e)
        {
            ThemDiem();
            btnThem.Enabled = true;
        }

        private void btnCapNhat_Click(object sender, EventArgs e)
        {
            ChinhSuaDiem();
            btnCapNhat.Enabled = true;
        }

        private void btnXoa_Click(object sender, EventArgs e)
        {
            XoaDiem();
            btnXoa.Enabled = true;
        }

        private void btnThoat_Click(object sender, EventArgs e)
        {
            DialogResult result = MessageBox.Show("Bạn có muốn thoát hay không?", "Hộp thoại", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            if (result == DialogResult.Yes)
                Close();
        }
    }
}
