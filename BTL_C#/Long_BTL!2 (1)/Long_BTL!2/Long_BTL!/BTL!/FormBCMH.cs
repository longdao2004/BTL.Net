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
using Microsoft.Reporting.WinForms;

namespace BTL_
{
    public partial class FormBCMH : Form
    {
        string strCon = @"Data Source=LONG\LONG9NGON;Initial Catalog=QuanLySinhVien;Integrated Security=True;Encrypt=True";
        SqlConnection myCon = null;
        public FormBCMH()
        {
            InitializeComponent();
        }

        private void FormMH_Load(object sender, EventArgs e)
        {
            if (myCon == null)
            {
                myCon = new SqlConnection(strCon);
            }

            string sql = "select * from MonHoc";
            SqlDataAdapter adapter = new SqlDataAdapter(sql, myCon);
            DataSet ds = new DataSet();
            adapter.Fill(ds, "MonHoc");

            this.reportViewer1.LocalReport.ReportEmbeddedResource = "BTL!.ReportMH.rdlc";
            ReportDataSource rds = new ReportDataSource();
            rds.Name = "DataSet1MH";
            rds.Value = ds.Tables["MonHoc"];
            this.reportViewer1.LocalReport.DataSources.Add(rds);

            this.reportViewer1.RefreshReport();
        }
    }
}
