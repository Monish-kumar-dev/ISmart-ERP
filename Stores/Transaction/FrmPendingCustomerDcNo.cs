using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;

namespace SWOT_MFG
{
    public partial class FrmPendingCustomerDcNo : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        BarcodeGenerator BG = new BarcodeGenerator();
        Blayer BL = new Blayer();
        int i;
        String StrAction, ErrorResult;
        public FrmPendingCustomerDcNo()
        {
            InitializeComponent();
        }

        private void FrmInvoiceApproval_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Stores", "Pending Customer DcNo");
            Approval();  
        }
        private void Approval()
        {
            FlxInvoiceApp.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.SelectGateInward("Approval","", new DataTable());
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    FlxInvoiceApp.Rows.Count += 1;
                    FlxInvoiceApp[FlxInvoiceApp.Rows.Count - 1, 1] = dt.Rows[i]["InwardNo"].ToString();
                    FlxInvoiceApp[FlxInvoiceApp.Rows.Count - 1, 2] = Convert.ToDateTime(dt.Rows[i]["InwardDate"]).ToString("dd/MM/yyyy");   
                }
            }
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            Approval();
        }

        private void BtnCustomerPOOk_Click(object sender, EventArgs e)
        {
            DataTable DtData6 = new DataTable();
            DataTable DtAllocate6 = new DataTable();
            DataRow DRow8;
            DtData6.Columns.Add(new DataColumn("InwardNo", typeof(string)));
            DtData6.Columns.Add(new DataColumn("InwardDate", typeof(string)));
            DtData6.Columns.Add(new DataColumn("DCNo", typeof(string)));
            DtData6.Columns.Add(new DataColumn("DCDate", typeof(string)));
            DtData6.Columns.Add(new DataColumn("SINO", typeof(int)));
            for (int j = 1; j < FlxInvoiceApp.Rows.Count; j++)
            {
                DRow8 = DtData6.NewRow();
                DRow8["InwardNo"] = Convert.ToString(FlxInvoiceApp[j, 1]);
                DRow8["InwardDate"] = Convert.ToString(FlxInvoiceApp[j, 2]);
                DRow8["DCNo"] = Convert.ToString(FlxInvoiceApp[j, 3]);
                DRow8["DCDate"] = Convert.ToDateTime(FlxInvoiceApp[j, 4]);
                DRow8["SINO"] = Convert.ToInt32(j);
                DtData6.Rows.Add(DRow8);
                DtAllocate6 = DtData6;
            }
            DataTable dt = new DataTable();
            for (i = 0; i < DtData6.Rows.Count; i++)
            {
                dt = BL.SelectGateInward("UpdateApproval", Convert.ToString(DtData6.Rows[i]["InwardNo"]), DtAllocate6);
            }
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                Approval();
        }
    }
}
