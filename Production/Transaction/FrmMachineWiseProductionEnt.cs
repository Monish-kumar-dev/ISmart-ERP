using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Data.SqlClient;
using System.Windows.Forms;
using System.Data.OleDb;
using C1.Win.C1FlexGrid;
using System.IO;


namespace SWOT_MFG
{
    public partial class FrmMachineWiseProductionEnt : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        //String AggregateEnum, ErrorResult;
        //int _intIncNo;
        //SqlConnection Con;
        System.Data.DataTable dt = new System.Data.DataTable();
        System.Data.DataTable dt1 = new System.Data.DataTable();

        private const int WM_NCLBUTTONDBLCLK = 0xA3;
        const int WM_SYSCOMMAND = 0x0112;
        const int SC_MOVE = 0xF010;
        protected override void WndProc(ref Message m)
        {
            if (m.Msg == WM_NCLBUTTONDBLCLK)
            {
                m.Result = IntPtr.Zero;
                return;
            }
            else if (m.Msg == WM_SYSCOMMAND)
            {
                int command = m.WParam.ToInt32() & 0xfff0;
                if (command == SC_MOVE)
                    return;
            }
            base.WndProc(ref m);
        }

        public FrmMachineWiseProductionEnt()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        public void Callsearch(String _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "ProductNo":
                       /// SW.SWComSearch("select distinct ProductNo,ProductName,a.CustomerCode,b.CustomerName from Tbl_ProductDetailsHd as a,Tbl_CustomerHt as b where a.CustomerCode=b.CustomerCode", "ProductNo", "a.ProductNo", "a.ProductName", this, "where", "Product No", "Product Name", "Desc", "a.CustomerCode", "Customer Code", "a.CustomerName", "Customer Name", "", "", "", "", "", "", "", 0, "");
                       //Select a.MachineCode,b.MachineName from tbl_machinehd a,Tbl_MachineMapping b where a.MachineCode=b.MachineCode and Employeecode='' 
                        if (MdlAuto.StrUserName != "SWOT" && MdlAuto.StrUserName != "swot1")
                        {
                            SW.SWComSearch("Select a.MachineCode,b.MachineName from tbl_machinehd a,Tbl_MachineMapping b where a.MachineCode=b.MachineCode and Employeecode='" + MdlAuto.StrLoginEmployeeCode + "' ", "ProductNo", "a.MachineCode", "b.MachineName", this, "where", "Machine Code", "Machine Name", "Desc", "", " ", "", " ", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                             SW.SWComSearch("Select MachineCode,MachineName from tbl_machinehd where 1=1 ", "ProductNo", "MachineCode", "MachineName", this, "where", "Machine Code", "Machine Name", "Desc", "", " ", "", " ", "", "", "", "", "", "", "", 0, "");

                        }
                      // SW.SWComSearch("Select MachineCode,MachineName from tbl_machinehd where 1=1 ", "ProductNo", "MachineCode", "MachineName", this, "where", "Machine Code", "Machine Name", "Desc", "", " ", "", " ", "", "", "", "", "", "", "", 0, "");
                        break;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {

                    case "ProductNo":
                        txtProductNo.Text = FrmView.listvar;
                        txtProductName.Text = FrmView.ListSubVar;
                        //txtCustomerGroup.Text = FrmView.ListSubVar1;
                        break;

                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {

                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmMachineWiseProduction");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {

            try
            {

            //    DataSet ds = new DataSet();


            //    GrdPOFlx.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
              
            //    GrdPOFlx.Tree.Style = TreeStyleFlags.CompleteLeaf;
            //    GrdPOFlx.Tree.Column = 0;
            //    GrdPOFlx.AllowMerging = AllowMergingEnum.RestrictCols;
            //    GrdPOFlx.AllowDragging = AllowDraggingEnum.Both;
            //    GrdPOFlx.AllowFreezing = AllowFreezingEnum.Both;
              

            //    GrdPOFlx.Rows.Count = 5;
            //    GrdPOFlx.Rows.Fixed = 5;
            //    GrdPOFlx.Cols.Count = 18;
            //    // allow merging (that's the whole point)

               

            //    for (int i = 0; i < GrdPOFlx.Cols.Count; i++)
            //        GrdPOFlx[0, i] = "Metal Forms Private Limited" ;
            //    for (int i = 0; i < GrdPOFlx.Cols.Count; i++)
            //        GrdPOFlx[1, i] = "";
            //    for (int i = 0; i < GrdPOFlx.Cols.Count; i++)
            //        GrdPOFlx[2, i] = "COST DATA";
            //    for (int i = 0; i < GrdPOFlx.Cols.Count; i++)
            //        GrdPOFlx[3, i] = "";
            //    for (int i = 0; i < GrdPOFlx.Cols.Count; i++)
            //        GrdPOFlx[4, i] = "ACTUAL";

            //    GrdPOFlx.Rows[0].AllowMerging = true;
            //    GrdPOFlx.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //    GrdPOFlx.Rows[1].AllowMerging = true;
            //    GrdPOFlx.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //    GrdPOFlx.Rows[2].AllowMerging = true;
            //    GrdPOFlx.Rows[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //    GrdPOFlx.Rows[3].AllowMerging = true;
            //    GrdPOFlx.Rows[3].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //    GrdPOFlx.Rows[4].AllowMerging = true;
            //    GrdPOFlx.Rows[4].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

            //    GrdPOFlx.ExtendLastCol = true;
            //    //////GrdTrial.Cols[0].Width = GrdTrial.Cols.DefaultSize / 4;
            //    GrdPOFlx.Tree.Style = TreeStyleFlags.Simple;
            //    GrdPOFlx.Tree.Column = 0;

            //    DataTable DtHeaderq = new DataTable();
            //    DtHeaderq = BL.BOMReport("Header", txtProductNo.Text, "");

            //    GrdPOFlx.Rows.Add();
            //    GrdPOFlx[5, 0] = "Product No :";
            //    GrdPOFlx[5, 1] = DtHeaderq.Rows[0]["ProductNo"].ToString();
            //    GrdPOFlx[5, 4] = "Revision No :";
            //    GrdPOFlx[5, 5] = DtHeaderq.Rows[0]["BOMNo"].ToString();
            //    GrdPOFlx.Rows.Add();
            //    GrdPOFlx[6, 0] = "PRODUCT NAME: ";
            //    GrdPOFlx[6, 1] = DtHeaderq.Rows[0]["ProductName"].ToString();
            //    GrdPOFlx[6, 4] = "Revision Date :";
            //    GrdPOFlx[6, 5] = DtHeaderq.Rows[0]["BOMDate"].ToString();
            //    GrdPOFlx.Rows.Add();
            //    GrdPOFlx[7, 0] = "CUSTOMER NAME: ";
            //    GrdPOFlx[7, 1] = DtHeaderq.Rows[0]["CustName"].ToString();
            //    GrdPOFlx[7, 4] = "Page No :";
            //    GrdPOFlx[7, 5] = "";// DtHeaderq.Rows[0]["BOMDate"].ToString();

            //    GrdPOFlx.Rows.Add();

            //    GrdPOFlx.Rows.Add();
            //    GrdPOFlx[9, 0] = "MATERIAL COST :";

            //    GrdPOFlx.Rows.Add();
                


            //    GrdPOFlx.Rows.Add();
            //    GrdPOFlx[11, 0] = "Raw Material :";
              
                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());

        
            }

                
        }

        private void FrmMRPReport_Load(object sender, EventArgs e)
        {
            try
            {
                
               
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmMRPReport_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                if (e.CloseReason == CloseReason.TaskManagerClosing)
                {
                    SqlConnection con = SW.SwotConnection();
                    con.Open();
                    SqlCommand cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0 Where UserName='" + MdlAuto.StrUserName + "'", con);
                    SqlDataReader TheReader = cmd.ExecuteReader();
                    TheReader.Close();
                    cmd.Dispose();
                    con.Close();
                    Environment.Exit(0);
                }
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

      

        private void txtProductNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("ProductNo");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmMachineWiseProduction");
            FrmV.Show(this);
        }

        private void txtProductNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("ProductNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmMachineWiseProduction");
                FrmV.Show(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void txtProductNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((int)e.KeyChar == (int)Keys.Enter)
            {
                SW.SWFormKeyPress(this, 13);
            }
            else
            {

                Callsearch("ProductNo");
                ////SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductCost");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmMachineWiseProduction");
                FrmV.Show(this);

            }
            {
                e.Handled = true;
            }
        }

        private void btnExport_Click(object sender, EventArgs e)
        {
            

            if (txtProductNo.Text != "")
            {
                DataTable Dt1 = new DataTable();
                Dt1 = BL.insertMachineStart(txtProductNo.Text, txtProductName.Text, MdlAuto.StrAccYear, MdlAuto.StrUserName, "Start");
                String RM=SW.SWGet_Name("RmConversion","viwRMMachine","MachineCode",txtProductNo.Text);
                if (RM == "1")
                {
                   
                   FrmShearingProdEntryDB InvoiceItemGraph = new FrmShearingProdEntryDB(txtProductNo.Text, txtProductName.Text);
                  //  OperatorwiseOperation InvoiceItemGraph = new OperatorwiseOperation(txtProductNo.Text, txtProductName.Text);
                    InvoiceItemGraph.WindowState = FormWindowState.Maximized;
                    InvoiceItemGraph.Show();
                    InvoiceItemGraph.BringToFront();

                }
                else
                {
                    OperatorwiseOperation InvoiceItemGraph = new OperatorwiseOperation(txtProductNo.Text, txtProductName.Text);
                    InvoiceItemGraph.WindowState = FormWindowState.Maximized;
                    InvoiceItemGraph.Show();
                    InvoiceItemGraph.BringToFront();
                }
                //////////////////////////////////////////////////////

            }
        }
    }
}



            
      