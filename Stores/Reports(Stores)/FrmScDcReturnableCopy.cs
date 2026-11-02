using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using C1.Win.C1FlexGrid;
using System.Reflection;
using System.Net;
using System.Net.Mail;
using System.Globalization;
using System.IO;
using System.Diagnostics;


namespace SWOT_MFG
{
    public partial class FrmScDcReturnableCopy : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        SWOTCommon SW1 = new SWOTCommon();
        Blayer BL = new Blayer();
        // int Count = 0;
        String StrAction, ErrorResult, Approveditem, ApproveditemUser;
        // Grid Column No 
        //private int Approval = 7;

        public FrmScDcReturnableCopy()
        {
            InitializeComponent();
        }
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
       public void ChangeRecord(String StrAction)
       {

           String StrFlagtype = "";
           if (StrAction == "Save")
           {
               StrFlagtype = "Insert";
               InsertTable(StrFlagtype);
           }
           
       }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            GridApproval.Rows.Count = 1;
            DataSet DS = BL.ScDcRetCopyApprovalSelect("BtnProcess", txtDcNo.Text, txtScCode.Text, txtFrmDt.Text, txtToDt.Text);
            if (DS.Tables[0].Rows.Count > 0)
            {
                for (int i = 0; i < DS.Tables[0].Rows.Count; i++)
                {
                    GridApproval.Rows.Add();
                    GridApproval[i + 1, 2] = DS.Tables[0].Rows[i]["DcNo"].ToString();
                    GridApproval[i + 1, 4] = DS.Tables[0].Rows[i]["DcDate"].ToString();
                    GridApproval[i + 1, 5] = DS.Tables[0].Rows[i]["SubContCode"].ToString();
                    GridApproval[i + 1, 6] = DS.Tables[0].Rows[i]["SubContName"].ToString();
                   
                }
                SW.SWRowHeaderNocomp(GridApproval);
            }

        }
        private void DisplayItemDetails()
        {

            GridApproval.Rows.Count = 1;
           
            DataSet DS = BL.ScDcRetCopyApprovalSelect("FillUnApprovedScDc", "", "", "","");
            if (DS.Tables[0].Rows.Count > 0)
            {
                for (int i = 0; i < DS.Tables[0].Rows.Count; i++)
                {
                    GridApproval.Rows.Add();
                    GridApproval[i + 1, 2] = DS.Tables[0].Rows[i]["DcNo"].ToString();
                    GridApproval[i + 1, 4] = DS.Tables[0].Rows[i]["DcDate"].ToString();
                    GridApproval[i + 1, 5] = DS.Tables[0].Rows[i]["SubContCode"].ToString();
                    GridApproval[i + 1, 6] = DS.Tables[0].Rows[i]["SubContName"].ToString();
                    
                }
                SW.SWRowHeaderNocomp(GridApproval);
            }
        }


        public void ShowRecords(SWOT_MFG.FrmViewNew FrmVNew)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                   

                    case "ReceivedBy":
                        int CurRow1 = GridApproval.RowSel;
                        if (SW.SWFlexGridCheckReapted(GridApproval, FrmViewNew.listvar, 8))
                        {
                            // GrdflxSuppPrice.Rows.Add();
                            GridApproval.AllowEditing = true;
                            GridApproval[CurRow1, 8] = FrmViewNew.listvar;                           
                        }                       
                        break;
                    case "DcNo":
                        txtDcNo.Text = FrmViewNew.listvar;                        
                        break;

                    case "SubConCode":
                        txtScCode.Text = FrmViewNew.listvar;
                        txtScName.Text = FrmViewNew.ListSubVar;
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
        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {

                    case "ReceivedBy":

                        SW.SWComSearch("ScDcRetCopyApproval", "ReceivedBy", "ReceivedBy", "", "", "", "", "", "", "", "", "");
                        //string str = "Select Distinct EmployeeName From Tbl_EmployeeMaster where 1=1";

                        //SW1.SWComSearch(str, "ReceivedBy", "EmployeeName", "", this, "where", "ReceivedBy", "", "desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            break;
                    case "DcNo":
                        if(txtDcNo.Text == "")
                        {
                            SW.SWComSearch("ScDcRetCopyApproval", "DcNOProcess", "DcNo", txtScCode.Text, txtFrmDt.Text, txtToDt.Text, "", "", "", "", "", "");
                        }
                           
                            break;
                    case "SubConCode":
                            if (txtScCode.Text=="")
                                SW.SWComSearch("ScDcRetCopyApproval", "SubCodeProcess", "SubConCode", txtDcNo.Text, txtFrmDt.Text, txtToDt.Text, "", "", "", "", "", "");
                            break;


                   
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnApprove_Click(object sender, EventArgs e)
        {

        }

        private void GridApproval_DoubleClick(object sender, EventArgs e)
        {
            if (GridApproval.ColSel == 8)
            {
                Callsearch("ReceivedBy");
                SWOT_MFG.FrmViewNew FrmVNew = new SWOT_MFG.FrmViewNew(this, "ScDcApproval");
                FrmVNew.Show(this);
            }
        }

        private void GridApproval_KeyDown(object sender, KeyEventArgs e)
        {

        }
        private void FillGrid()
        {
            //GrdFillGrid.Rows.Clear();
            DataSet DS = new DataSet();
            DS = BL.ScDcRetCopyApprovalSelect("FillUnApprovedScDc", txtDcNo.Text, txtScCode.Text, txtFrmDt.Text, txtToDt.Text);
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                GridApproval.AutoGenerateColumns = false;
                GridApproval.DataSource = DS.Tables[0];
                SW.SWRowHeaderNocomp(GridApproval);
               // SW.SWRowHeaderNo(GridApproval);
            }
            else
            {
                GridApproval.AutoGenerateColumns = false;
                GridApproval.DataSource = DS.Tables[0];
                GridApproval.Refresh();
            }
            //int row = DS.Tables[0].Rows.Count;
            //if (row>0)
            //{
            //    for(int i=0;i<row;i++)
            //    {
            //        GrdFillGrid.Rows.Add();
            //        GrdFillGrid.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["DesMemoNo"].ToString();
            //        GrdFillGrid.Rows[i].Cells[1].Value = Convert.ToDateTime( DS.Tables[0].Rows[i]["DesMemoDate"]).ToString("dd/MM/yyyy");
            //        GrdFillGrid.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["SubContCode"].ToString();
            //        GrdFillGrid.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["SubContName"].ToString();
            //    }
            //}
        }


        private void FrmScDcReturnableCopy_Load(object sender, EventArgs e)
        {

            txtFrmDt.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            txtToDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            DisplayItemDetails();
        }

        private void dTPic1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                txtFrmDt.Text = Convert.ToDateTime(dTPic1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void dTPic2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                txtToDt.Text = Convert.ToDateTime(dTPic2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

       
        

        private void txtDcNo_DoubleClick(object sender, EventArgs e)
      {   
            try
           {
            Callsearch("DcNo");
            SWOT_MFG.FrmViewNew FrmVNew = new SWOT_MFG.FrmViewNew(this, "ScDcApproval");
            FrmVNew.Show(this);
          }
            
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
    }

        private void txtDcNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                
                    if (e.KeyCode != Keys.Escape)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("DcNo");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ScDcApproval");
                            FrmV.Show(this);
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
                    }
                

                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtDcNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
               
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("DcNo");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ScDcApproval");
                        FrmV.Show(this);
                    }
                
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtScCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SubConCode");
                SWOT_MFG.FrmViewNew FrmVNew = new SWOT_MFG.FrmViewNew(this, "ScDcApproval");
                FrmVNew.Show(this);
            }

            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtScCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {

                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SubConCode");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ScDcApproval");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }


                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtScCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SubConCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ScDcApproval");
                    FrmV.Show(this);
                }

                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            int Count = 0;
            int RowCount = GridApproval.Rows.Count;
            int j = 0, i = 0;
            while (j < RowCount - 1)
            {

                if (Convert.ToBoolean(GridApproval[j + 1, 11]) != true)
                {
                    Count = Count + 1;
                    j = j + 1;
                }


                //else if (Convert.ToBoolean(GridItemApproval[j + 1, 11]) != true)
                //{
                //    Count = Count + 1;
                //    j = j + 1;
                //}
                else
                {
                    j = j + 1;
                }

            }
            if (RowCount != Count + 1)
            {
                while (i < RowCount - 1)
                {
                   
                    if (Convert.ToBoolean(GridApproval[i + 1, 11]) != true)
                    {
                        GridApproval.Rows.Remove(GridApproval.Rows[i + 1]);
                        RowCount = GridApproval.Rows.Count;
                        SW.SWRowHeaderNocomp(GridApproval);
                    }
                    else
                    {
                        i = i + 1;
                    }
                }
            }
            else
            {
                MessageBox.Show("Please Select Any One ");
                GridApproval.Col = 11;
                return;
            }




            if (BtnSubmit.Text == "&Submit")
            {
                StrAction = "Save";

                SW.SWTxtBoxReadOnlyFalse(this);
                SW.SWFormButtonStatus(this, StrAction);
                GridApproval.Enabled = true;
                GridApproval.Tag = "OOOOOOOSSOO";

                if (SW.SWFlxGridValidate(GridApproval))
                {
                    if (MessageBox.Show("Do you want to Save the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        ChangeRecord(StrAction);
                        DisplayItemDetails();
                        // BtnEnable();
                    }
                }
            }            
            Clear();
            txtFrmDt.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            txtToDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");

        }

        private void InsertTable(string FlagType)
        {
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataRow DRow = null;
            int j = 1;
            DtData.Columns.Add(new DataColumn("DcNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("DcDate", typeof(String)));
            DtData.Columns.Add(new DataColumn("SubContCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("SubContName", typeof(String)));
            DtData.Columns.Add(new DataColumn("ReceivedBy", typeof(String)));
            DtData.Columns.Add(new DataColumn("ReceivedDate", typeof(String)));
            DtData.Columns.Add(new DataColumn("SlNo", typeof(int)));

            for (int i = 0; i < GridApproval.Rows.Count; i++)
            {
                //String Approved = Convert.ToString(GridApproval[i, 11]);
                String Approved1 = Convert.ToString(GridApproval[i, 11]);
                String ChkApproved;
                if (Approved1 == "True")
                {
                    ChkApproved = "1";
                }
                else
                {
                    ChkApproved = "0";
                }

                //if (Approved1 == "True")
                //{
                //    ChkApproved = "1";
                //}
                //else
                //{
                //    ChkApproved = "0";
                //}

                if (ChkApproved == "1")
                {
                    DRow = DtData.NewRow();
                    DRow["DcNo"] = Convert.ToString(GridApproval[i, 2]);
                    DRow["DcDate"] = Convert.ToString(GridApproval[i, 4]);
                    DRow["SubContCode"] = Convert.ToString(GridApproval[i, 5]);
                    DRow["SubContName"] = Convert.ToString(GridApproval[i, 6]);
                    DRow["ReceivedBy"] = Convert.ToString(GridApproval[i, 8]);
                   // DRow["UserId"] = MdlAuto.StrUserName;
                    DRow["ReceivedDate"] = SW.SWDateNow();
                    DRow["SlNo"] = Convert.ToInt32(i + 1);
                   // Approveditem = Approveditem + "Item " + " " + j + ":" + " " + Convert.ToString(GridApproval[i, 5]) + "  " + "----> " + Convert.ToString(GridApproval[i, 6]) + Environment.NewLine;
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                    j++;
                }
            }

            DtInsert = BL.ScDcRetCopyApproval(DtAllocate, "Insert", "");

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);               
                GridApproval.Rows.Count = 1;
                SW.SWCntrlsClear(this);
                //SW.SetFunctionalrights("Purchase", "Item Approval");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                SW.SetFunctionalrights("Purchase", "Item Approval");
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                GridApproval.Rows.Count = 1;
                SW.SWCntrlsClear(this);
                DisplayItemDetails();
               
            }
            Clear();
            txtFrmDt.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            txtToDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
        }
        private void Clear()
        {
            txtDcNo.Clear();
            txtScCode.Clear();
            txtScName.Clear();
            txtFrmDt.Clear();
            txtToDt.Clear();
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            Clear();
            DisplayItemDetails();
            txtFrmDt.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            txtToDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
        }

        private void label1_Click(object sender, EventArgs e)
        {

        }

        private void btn3_Click(object sender, EventArgs e)
        {
            //if (CmbPrint.Text == "Export To Excel")
            //{
                SaveFileDialog sfd = new SaveFileDialog();

                sfd.Filter = "Excel (*.xls)|*.xls";

                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    GridApproval.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);
                }
          //  }
        }

        private void GridApproval_Click(object sender, EventArgs e)
        {

        }

    }
}
