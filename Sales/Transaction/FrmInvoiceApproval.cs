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
    public partial class FrmInvoiceApproval : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        BarcodeGenerator BG = new BarcodeGenerator();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        public FrmInvoiceApproval()
        {
            InitializeComponent();
        }

        private void FrmInvoiceApproval_Load(object sender, EventArgs e)
        {
            Approval();  
        }
        private void Approval()
        {
            FlxInvoiceApp.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.SelectInvoiceApp("Approval", new DataTable());
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    FlxInvoiceApp.Rows.Count += 1;
                    FlxInvoiceApp[FlxInvoiceApp.Rows.Count - 1, 0] = dt.Rows[i]["SINo"].ToString();
                    FlxInvoiceApp[FlxInvoiceApp.Rows.Count - 1, 1] = dt.Rows[i]["InvoiceNo"].ToString();
                    FlxInvoiceApp[FlxInvoiceApp.Rows.Count - 1, 2] =Convert.ToDateTime( dt.Rows[i]["InvoiceDate"]).ToString("dd/MM/yyyy");
                    FlxInvoiceApp[FlxInvoiceApp.Rows.Count - 1, 3] = dt.Rows[i]["CustomerCode"].ToString();
                    FlxInvoiceApp[FlxInvoiceApp.Rows.Count - 1, 4] = dt.Rows[i]["CustomerName"].ToString();
                }
            }
        }

        private void FlxInvoiceApp_Validated(object sender, EventArgs e)
        {
           
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            Approval();
        }

        private void FlxInvoiceApp_Validated_1(object sender, EventArgs e)
        {
        }

        private void FlxInvoiceApp_Validating(object sender, CancelEventArgs e)
        {
            
        }

        private void FlxInvoiceApp_Click(object sender, EventArgs e)
        {
            
        }

        private void BtnCustomerPOOk_Click(object sender, EventArgs e)
        {
            if (FlxInvoiceApp.Rows.Count > 0)
            {
                if (MessageBox.Show("Do u want to approve?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    DataTable dt = new DataTable();
                    DataTable DtInsert = new DataTable();
                    DataTable DtData = new DataTable();
                    DataTable DtAllocate = new DataTable();
                    DataRow DRow = null;
                    int j = 1;

                    DtData.Columns.Add(new DataColumn("InvoiceNo", typeof(String)));
                    for (int k = 0; k < FlxInvoiceApp.Rows.Count; k++)
                    {
                        String Approved = Convert.ToString(FlxInvoiceApp[k, 5]);
                        String ChkApproved;
                        if (Approved == "True")
                        {
                            ChkApproved = "1";
                        }
                        else
                        {
                            ChkApproved = "0";
                        }
                        if (ChkApproved == "1")
                        {
                            DRow = DtData.NewRow();
                            DRow["InvoiceNo"] = Convert.ToString(FlxInvoiceApp[k, 1]);
                            DtData.Rows.Add(DRow);
                            DtAllocate = DtData;
                            j++;
                        }
                    }
                    dt = BL.SelectInvoiceApp("UpdateApproval", DtAllocate);
                    ErrorResult = BL.checkErrorinDatatable(dt);

                    if (ErrorResult == "No Error" || ErrorResult == "No Records")
                    {
                        MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                        if (MessageBox.Show("Do you want Print the Report", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            for (int r = 0; r < FlxInvoiceApp.Rows.Count; r++)
                            {
                                if (Convert.ToString(FlxInvoiceApp[r, 5]) == "True")
                                {
                                    string strFormula = "({Tbl_InvoiceHd1.InvoiceNo} = '" + Convert.ToString(FlxInvoiceApp[r, 1]) + "')";
                                    string cbotype = SW.SWGet_Name("Type", "Tbl_InvoiceHd1", "InvoiceNo", Convert.ToString(FlxInvoiceApp[r, 1]));
                                    if (cbotype == "Regular")
                                    {
                                        FrmRptView frmrep1 = new FrmRptView("Reports//InvoiceNew.rpt", strFormula, "all", "", "", 0, "");
                                        frmrep1.Show();
                                    }
                                    else
                                    {
                                        FrmRptView frmrep2 = new FrmRptView("Reports//InvoiceGensure.rpt", strFormula, "all", "", "", 0, "");
                                        frmrep2.Show();
                                    }
                                }
                            }
                        }
                    }
                }
            }
        }
    }
}
