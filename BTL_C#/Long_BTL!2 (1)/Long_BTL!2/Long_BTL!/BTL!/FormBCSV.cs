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
    public partial class FormBCSV : Form
    {
        string strCon = @"Data Source=VIVY;Initial Catalog=QuanLySinhVien;Integrated Security=True;TrustServerCertificate=True";
        SqlConnection myCon = null;

        public FormBCSV()
        {
            InitializeComponent();
        }

        private void FormBCSV_Load(object sender, EventArgs e)
        {
            if (myCon == null)
            {
                myCon = new SqlConnection(strCon);
            }

            string sql = "select * from SinhVien";
            SqlDataAdapter adapter = new SqlDataAdapter(sql, myCon);
            DataSet ds = new DataSet();
            adapter.Fill(ds, "SinhVien");

            this.reportViewer1.LocalReport.ReportPath = "ReportSV.rdlc";
            ReportDataSource rds = new ReportDataSource();
            rds.Name = "DataSet1SV";
            rds.Value = ds.Tables["SinhVien"];
            this.reportViewer1.LocalReport.DataSources.Add(rds);

            this.reportViewer1.RefreshReport();
        }
    }
}
