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
using OfficeOpenXml;
using System.IO;
using LicenseContext = OfficeOpenXml.LicenseContext;
using Microsoft.Office.Interop.Word;
using System.Reflection;
using Application = Microsoft.Office.Interop.Word.Application;

namespace BTL_
{
    public partial class FormLop : Form
    {
        string strCon = @"Data Source=LONG\LONG9NGON;Initial Catalog=QuanLySinhVien;Integrated Security=True";
        public FormLop()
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
        private void HienThiDSLop()
        {
            MoKetNoi();

            // lenh truy van
            string query = "select * from LopHoc";

            adapter = new SqlDataAdapter(query, sqlCon);
            SqlCommandBuilder builder = new SqlCommandBuilder(adapter);
            ds = new DataSet();
            adapter.Fill(ds, "LopHoc");
            dgvMonHoc.DataSource = ds.Tables["LopHoc"];
        }

        // ham cap nhat lop

        private void CapNhatLop()
        {
            if (vt == -1) return;
            MoKetNoi();

            DataRow row = ds.Tables["LopHoc"].Rows[vt];
            row["MaLop"] = txtMaLop.Text.Trim();
            row["tenLop"] = txtTenLop.Text.Trim();

            int kq = adapter.Update(ds.Tables["LopHoc"]);
            if (kq > 0)
            {
                MessageBox.Show("Cập nhật lớp thành công!");
                HienThiDSLop();
            }
            else
            {
                MessageBox.Show("Cập nhật lớp không thành công!");
            }
            XoaDuLieu();
            btnCapNhat.Enabled = true;
            btnXoa.Enabled = true;
           
        }

        // ham xoa du lieu
        private void XoaDuLieu()
        {
            txtMaLop.Clear();
            txtTenLop.Clear();
        }

        // ham them lop

        private void ThemLop()
        {
            MoKetNoi();

            DataRow row = ds.Tables["LopHoc"].NewRow();
            row["MaLop"] = txtMaLop.Text.Trim();
            row["TenLop"] = txtTenLop.Text.Trim();

            ds.Tables["LopHoc"].Rows.Add(row);

            int kq = adapter.Update(ds.Tables["LopHoc"]);
            if (kq > 0) 
            {
                MessageBox.Show("Thêm lớp học thành công");
                HienThiDSLop();
            }
            else
            {
                MessageBox.Show("Thêm lớp học không thành công");
            }
            XoaDuLieu();
            
        }

        // ham xoa lop
        private void XoaLop()
        {
           
                if (vt == -1) return;
                MoKetNoi();
                DataRow row = ds.Tables["LopHoc"].Rows[vt];
                row.Delete();
                int kq = adapter.Update(ds.Tables["LopHoc"]);
                if (kq > 0)
                {
                    MessageBox.Show("Xóa lớp thành công!");
                    HienThiDSLop();
                }
                else
                {
                    MessageBox.Show("Xóa lớp không thành công!");
                }
                XoaDuLieu();
            btnCapNhat.Enabled = true;
            btnXoa.Enabled = true;
            
        }
        private void btnBaoCao_Click(object sender, EventArgs e)
        {
            BaoCaoTuDTGV();
        }
        // ham bao cao

        private void BaoCaoTuDTGV()
        {
            // Kiểm tra nếu DataGridView không có dữ liệu
            if (dgvMonHoc.Rows.Count == 0)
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
                    var table = document.Tables.Add(paragraph.Range, dgvMonHoc.Rows.Count + 1, dgvMonHoc.Columns.Count);
                    table.Borders.Enable = 1;

                    for (int i = 0; i < dgvMonHoc.Columns.Count; i++)
                    {
                        table.Cell(1, i + 1).Range.Text = dgvMonHoc.Columns[i].HeaderText;
                        table.Cell(1, i + 1).Range.Bold = 1;
                        table.Cell(1, i + 1).Range.Font.Name = "Arial";
                    }

                    for (int i = 0; i < dgvMonHoc.Rows.Count; i++)
                    {
                        for (int j = 0; j < dgvMonHoc.Columns.Count; j++)
                        {
                            if (dgvMonHoc.Rows[i].Cells[j].Value != null)
                            {
                                table.Cell(i + 2, j + 1).Range.Text = dgvMonHoc.Rows[i].Cells[j].Value.ToString();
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

        int vt = -1;
        private void dgvMonHoc_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            vt = e.RowIndex;
            if (vt == -1) return;

            DataRow row = ds.Tables["LopHoc"].Rows[vt];
            txtMaLop.Text = row["MaLop"].ToString().Trim();
            txtTenLop.Text = row["TenLop"].ToString().Trim();

            btnXoa.Enabled = true;
            btnCapNhat.Enabled = true;
            btnThem.Enabled = true;
        }

        private void FormLop_Load(object sender, EventArgs e)
        {
            HienThiDSLop();

            btnThem.Enabled = true;
            btnXoa.Enabled=true;
            btnCapNhat.Enabled = true;
        }

        private void btnThoat_Click(object sender, EventArgs e)
        {
            DialogResult result = MessageBox.Show("Bạn có muốn thoát hay không?", "Hộp thoại", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            if (result == DialogResult.Yes)
                Close();
        }

        private void btnCapNhat_Click(object sender, EventArgs e)
        {
            btnCapNhat.Enabled=true;
            CapNhatLop();
        }

        private void btnThem_Click(object sender, EventArgs e)
        {
            btnThem.Enabled=true;
            ThemLop();           
        }

        private void btnXoa_Click(object sender, EventArgs e)
        {
            if (vt == -1) return;
            DialogResult result = MessageBox.Show("Bạn xác định xóa lớp này hay không?", "Hộp thoại", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
            if (result == DialogResult.Yes)
            {
                XoaLop();
            }
            else
            {
                btnXoa.Enabled = false;
            }
        }
    }
}
