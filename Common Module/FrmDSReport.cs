using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Data.SqlClient;
using System.Data.Sql;
using System.Drawing;
//using ISmart.bin.Debug.DataReport;
using System.Text;
using System.Windows.Forms;

using System.IO;
namespace SWOT_MFG
{
    public partial class FrmDSReport : Form
    {
               
        public FrmDSReport()
        {
            InitializeComponent();
        }

        //private void FrmDSReport_Load(object sender, EventArgs e)
        //{

        //    CashPaymentdata1 objRpt;
        //    // Creating object of our report.
        //    objRpt = new CashPaymentdata1();

        //    String ConnStr = "Data Source=KARTHI-LAP;Initial Catalog=MayaERP1314;User ID=sa;password=swot@123";

        //    SqlConnection myConnection = new SqlConnection(ConnStr);


        //    String Query1 = " select * from viwCashPaymentReport";

        //    SqlDataAdapter adapter = new SqlDataAdapter(Query1, ConnStr);

        //    DataSet Ds = new DataSet();

        //    // here my_dt is the name of the DataTable which we created in the designer view.
        //    adapter.Fill(Ds, "my_dt");

        //    if (Ds.Tables[0].Rows.Count == 0)
        //    {
        //        MessageBox.Show("No data Found", "CrystalReportWithOracle");
        //        return;
        //    }

        //    // Setting data source of our report object
        //    objRpt.SetDataSource(Ds);

        //    //CrystalDecisions.CrystalReports.Engine.TextObject root;
        //    //root = (CrystalDecisions.CrystalReports.Engine.TextObject)objRpt.ReportDefinition.ReportObjects["txt_header"];
        //    //root.Text = "Sample Report By Using Data Table!!";

        //    // Binding the crystalReportViewer with our report object. 
        //    crystalReportViewer1.ReportSource = objRpt;

        //    //SqlConnection con = sw.SwotConnection();
        //    //DataSet ds1 = new DataSet();
        //    //SqlDataAdapter sda = new SqlDataAdapter("Select * from viwCashPaymentReport", con);
        //    //sda.Fill(ds1, "my_dt");
        //    //CashPaymentData rpt = new CashPaymentData();
        //    //rpt.SetDataSource(ds1);
        //    //CrystalDecisions.Windows.Forms.CrystalReportViewer crys2 = new CrystalDecisions.Windows.Forms.CrystalReportViewer();
        //    //crys2.ReportSource = rpt;
        //}

        //private void FrmDSReport_FormClosing(object sender, FormClosingEventArgs e)
        //{
        //    e.Cancel = true;
        //    this.Hide();
        //}

        //private void FrmDSReport_KeyPress(object sender, KeyPressEventArgs e)
        //{
        //    try
        //    {
        //        //sw.EscapeEvent(this, e);
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //       // BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}
    }
}
