using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace BTL_
{
    public partial class FormMain : Form
    {
        public FormMain()
        {
            InitializeComponent();
        }

        //hàm add form lên gruopbox grbHTTT
        public void AddForm(Form form)
        {
            //xóa các control có trên gruopbox
            this.grbHTTT.Controls.Clear();
            form.TopLevel = false;
            form.AutoScroll = true;
            //bỏ viền form
            form.FormBorderStyle = FormBorderStyle.None;
            form.Dock = DockStyle.Fill;
            //this.Text = form.Text;
            this.grbHTTT.Controls.Add(form);
            form.Show();
        }

        private void quayLạiĐăngNhậpToolStripMenuItem_Click(object sender, EventArgs e)
        {
            this.Hide(); // Ẩn form hiện tại (MainForm)
            FormDangNhap formDangNhap = new FormDangNhap();
            formDangNhap.ShowDialog();
            this.Close(); // Đóng form hiện tại sau khi đăng xuất
        }

        private void qLSINHVIENToolStripMenuItem_Click(object sender, EventArgs e)
        {
            var form = new FormSV();
            AddForm(form);
        }

        private void FormMain_Load(object sender, EventArgs e)
        {

        }

        private void đăngXuấtToolStripMenuItem_Click(object sender, EventArgs e)
        {
            DialogResult result = MessageBox.Show("Bạn có muốn đăng xuất hay không?", "Hộp thoại", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            if (result == DialogResult.Yes)
            {
                Application.Exit();
            }
        }

        private void qLGIANGVIENToolStripMenuItem_Click(object sender, EventArgs e)
        {
            var form = new FormDiem();
            AddForm(form);
        }

        private void lỚPToolStripMenuItem_Click(object sender, EventArgs e)
        {
            var form = new FormLop();
            AddForm(form);
        }

        private void mÔNHỌCToolStripMenuItem_Click(object sender, EventArgs e)
        {
            var form = new FormMonHoc();
            AddForm(form);
        }
    }
}
