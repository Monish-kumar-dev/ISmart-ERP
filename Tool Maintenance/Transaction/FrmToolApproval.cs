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
    public partial class FrmToolApproval : Form
    {

        SWOTCommonNew SW = new SWOTCommonNew();
        BarcodeGenerator BG = new BarcodeGenerator();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;

        public FrmToolApproval()
        {
            InitializeComponent();
        }

        private void FrmToolApproval_Load(object sender, EventArgs e)
        {
            Approval();  
        }

        private void Approval()
        {
            GrdTollApprove.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.ToolApproval("Approval", new DataTable());
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdTollApprove.Rows.Count += 1;
                    GrdTollApprove[GrdTollApprove.Rows.Count - 1, 1] = dt.Rows[i]["DesignNo"].ToString();
                    GrdTollApprove[GrdTollApprove.Rows.Count - 1, 2] = dt.Rows[i]["RevisionNo"].ToString();
                }
            }
            SW.SWRowHeaderNocomp(GrdTollApprove);
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            Approval();
        }

        private void BtnApprove_Click(object sender, EventArgs e)
        {
            if (GrdTollApprove.Rows.Count > 0)
            {

                
                if (MessageBox.Show("Do you want to approve?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    DataTable dt = new DataTable();
                    DataTable DtInsert = new DataTable();
                    DataTable DtData = new DataTable();
                    DataTable DtAllocate = new DataTable();
                    DataRow DRow = null;
                    int j = 1;

                    DtData.Columns.Add(new DataColumn("DrawingNo", typeof(String)));
                    DtData.Columns.Add(new DataColumn("RevisionNo", typeof(String)));
                    for (int k = 0; k < GrdTollApprove.Rows.Count; k++)
                    {
                        String Approved = Convert.ToString(GrdTollApprove[k, 3]);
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
                            DRow["DrawingNo"] = Convert.ToString(GrdTollApprove[k, 1]);
                            DRow["RevisionNo"] = Convert.ToString(GrdTollApprove[k, 2]);
                            DtData.Rows.Add(DRow);
                            DtAllocate = DtData;
                            j++;
                        }
                    }
                    dt = BL.ToolApproval("UpdateApproval", DtAllocate);
                    ErrorResult = BL.checkErrorinDatatable(dt);

                    if (ErrorResult == "No Error" || ErrorResult == "No Records")
                    {
                        MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                        Approval();
                    }
                }
            }
        }
    }
}
