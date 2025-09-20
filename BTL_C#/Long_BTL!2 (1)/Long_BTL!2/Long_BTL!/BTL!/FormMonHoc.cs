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
    public partial class FormMonHoc : Form
    {
        string strCon = @"Data Source=LONG\LONG9NGON;Initial Catalog=QuanLySinhVien;Integrated Security=True";
        public FormMonHoc()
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

        //Ham hien danh sach mon hoc
        private void HienThiDanhSachMonHoc()
        {
            MoKetNoi();

            string querry = "select * from MonHoc";

            adapter = new SqlDataAdapter(querry, sqlCon);
            SqlCommandBuilder builder = new SqlCommandBuilder(adapter);
            ds = new DataSet();
            adapter.Fill(ds, "MonHoc");
            dgvMonHoc.DataSource = ds.Tables["MonHoc"];
        }

        //Ham them mon hoc
        private void ThemMonHoc()
        {
            MoKetNoi();

            DataRow row = ds.Tables["MonHoc"].NewRow();
            row["MaMonHoc"] = txtMaMonHoc.Text.Trim();
            row["TenMonHoc"] = txtTenMonHoc.Text.Trim();
            row["SoTinChi"] = txtSoTinChi.Text.Trim();

            ds.Tables["MonHoc"].Rows.Add(row);
            int kq = adapter.Update(ds.Tables["MonHoc"]);
            if (kq > 0)
            {
                MessageBox.Show("Thêm môn học thành công");
                HienThiDanhSachMonHoc();
            }
            else
            {
                MessageBox.Show("Thêm môn học thất bại");
            }
            XoaDuLieu();
        }

        //Ham chinh sua mon hoc
        private void ChinhSuaMonHoc()
        {
            if (vt == -1) return;
            MoKetNoi();

            DataRow row = ds.Tables["MonHoc"].Rows[vt];
            row.BeginEdit();
            row["MaMonHoc"] = txtMaMonHoc.Text.Trim();
            row["TenMonHoc"] = txtTenMonHoc.Text.Trim();
            row["SoTinChi"] = txtSoTinChi.Text.Trim();
            row.EndEdit();

            int kq = adapter.Update(ds.Tables["MonHoc"]);
            if (kq > 0)
            {
                MessageBox.Show("Cập nhật môn học thành công");
                HienThiDanhSachMonHoc();
            }
            else
            {
                MessageBox.Show("Cập nhật môn học thất bại");
            }
            XoaDuLieu();
            btnXoa.Enabled = true;
            btnCapNhat.Enabled = true;
            btnXoa.Enabled = true;
        }

        //Ham xoa mon hoc
        private void XoaMonHoc()
        {

            if (vt == -1) return;
            MoKetNoi();
            DataRow row = ds.Tables["MonHoc"].Rows[vt];
            row.Delete();
            int kq = adapter.Update(ds.Tables["MonHoc"]);
            if (kq > 0)
            {
                MessageBox.Show("Xóa môn học thành công");
                HienThiDanhSachMonHoc();
            }
            else
            {
                MessageBox.Show("Xóa môn học thất bại");
            }
            XoaDuLieu();
            btnXoa.Enabled = true;
            btnCapNhat.Enabled = true;
            btnThem.Enabled = true;
        }

        //Ham xoa du lieu
        private void XoaDuLieu()
        {
            txtMaMonHoc.Clear();
            txtTenMonHoc.Clear();
            txtSoTinChi.Clear();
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

            DataRow row = ds.Tables["MonHoc"].Rows[vt];
            txtMaMonHoc.Text = row["MaMonHoc"].ToString().Trim();
            txtTenMonHoc.Text = row["TenMonHoc"].ToString().Trim();
            txtSoTinChi.Text = row["SoTinChi"].ToString().Trim();

            btnXoa.Enabled = true;
            btnCapNhat.Enabled = true;
            btnThem.Enabled = true;
        }

        private void dgvMonHoc_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            
        }

        private void btnThem_Click(object sender, EventArgs e)
        {
            ThemMonHoc();
            btnThem.Enabled = true;
        }

        private void btnCapNhat_Click(object sender, EventArgs e)
        {
            ChinhSuaMonHoc();
            btnCapNhat.Enabled = true;
        }

        private void btnXoa_Click(object sender, EventArgs e)
        {
            XoaMonHoc();
            btnXoa.Enabled = true;
        }

        private void btnThoat_Click(object sender, EventArgs e)
        {
            DialogResult result = MessageBox.Show("Bạn có muốn thoát hay không?", "Hộp thoại", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            if (result == DialogResult.Yes)
                Close();
        }

        private void FormMonHoc_Load(object sender, EventArgs e)
        {
            HienThiDanhSachMonHoc();

            btnXoa.Enabled = true;
            btnCapNhat.Enabled = true;
            btnThem.Enabled=true;
        }

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }
    }
}
