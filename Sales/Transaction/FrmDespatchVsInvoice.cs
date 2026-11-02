using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;


namespace SWOT_MFG
{
    public partial class FrmDespatchVsInvoice : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        String Reason = "";
        
        int IncNo;
        public FrmDespatchVsInvoice()
        {
            InitializeComponent();
        }
        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                IncNo = SW.SWGetMaxCode("Tbl_DespatchVsInvoiceHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                TxtTransNo.Text = Convert.ToString(string.Format("{0:D5}", IncNo));
                TxtTransDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
               
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTransDate.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTransDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
            }
        }
        private void TxtLocationCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DespatchVsInvoice");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            LblHelp1.Visible = true;
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DespatchVsInvoice");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            }
            e.Handled = true;    
        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DespatchVsInvoice");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;   
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            LblHelp1.Visible = false;
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            GridDespatchVsInvoice.Rows.Count = 1;
            DataTable DT = BL.SelectDespatchVsInvoice(TxtCustomerCode.Text, TxtLocationCode.Text, TxtTransDate.Text, "Process");
            if (DT.Rows.Count > 0)
            {
                for (int i = 0; i < DT.Rows.Count; i++)
                {
                    GridDespatchVsInvoice.Rows.Add();
                    GridDespatchVsInvoice[i + 1, 1] = DT.Rows[i]["PlanNo"].ToString();
                    GridDespatchVsInvoice[i + 1, 2] = Convert.ToDateTime(DT.Rows[i]["PlanDate"]).ToString("dd/MM/yyyy");
                    GridDespatchVsInvoice[i + 1, 3] = DT.Rows[i]["CustomerCode"].ToString();
                    GridDespatchVsInvoice[i + 1, 4] = DT.Rows[i]["CustomerName"].ToString();
                    GridDespatchVsInvoice[i + 1, 5] = DT.Rows[i]["PartNo"].ToString();
                    GridDespatchVsInvoice[i + 1, 6] = DT.Rows[i]["CustomerPartNo"].ToString();
                    GridDespatchVsInvoice[i + 1, 7] = DT.Rows[i]["PartName"].ToString();
                    GridDespatchVsInvoice[i + 1, 8] = DT.Rows[i]["PlanQuantity"].ToString();
                    GridDespatchVsInvoice[i + 1, 9] = DT.Rows[i]["Qty"].ToString();
                    GridDespatchVsInvoice[i + 1, 10] = DT.Rows[i]["BalQty"].ToString();
            
                }
                SW.SWRowHeaderNocomp(GridDespatchVsInvoice);
            }
        }

        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertTable(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertTable(StrFlagtype);
            }
        }

        private void InsertTable(string FlagType)
        {
            if (StrAction == "Save")
            {
                CodeGen();
            }
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            string com = TxtLocationCode.Text + TxtTransNo.Text + "/" + TxtAccYear.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("TransNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("DespatchNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("CustomerCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("PartNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("PlanQty", typeof(string)));
            DtData.Columns.Add(new DataColumn("InvoiceQty", typeof(string)));
            DtData.Columns.Add(new DataColumn("BalanceQty", typeof(string)));
            DtData.Columns.Add(new DataColumn("ReasonCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINo", typeof(string)));

            for (int i = 0; i < GridDespatchVsInvoice.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["TransNo"] = Convert.ToString(com);
                DRow["DespatchNo"] = Convert.ToString(GridDespatchVsInvoice[i + 1, 1]);
                DRow["CustomerCode"] = Convert.ToString(GridDespatchVsInvoice[i + 1, 3]);
                DRow["PartNo"] = Convert.ToString(GridDespatchVsInvoice[i + 1, 5]);
                DRow["PlanQty"] = Convert.ToString(GridDespatchVsInvoice[i + 1, 8]);
                DRow["InvoiceQty"] = Convert.ToString(GridDespatchVsInvoice[i + 1, 9]);
                DRow["BalanceQty"] = Convert.ToString(GridDespatchVsInvoice[i + 1, 10]);
                DRow["ReasonCode"] = Convert.ToString(GridDespatchVsInvoice[i + 1, 11]);
                DRow["SINo"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            DtInsert = BL.DespatchVsInvoice(com, TxtTransDate.Text, TxtTransNo.Text, TxtAccYear.Text, SWOT_MFG.MdlAuto.StrUserName, SW.SWDateNow(),
            TxtLocationCode.Text, FlagType, DtAllocate);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                GridDespatchVsInvoice.Rows.Count = 1;
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                BtnSubmit.Text = "&Submit";
                //DisplayLock();
              
                //SW.SetFunctionalrights("Stores", "Gate Outward");
                //SW.SWFormButtonStatus(this, StrAction);
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }
        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Location":
                        SW.SWComSearch("SELECT distinct A.LocationCode,A.LocationName FROM  Tbl_Location A where 1 = 1", "Location", "A.LocationCode", "A.LocationName", this, "where", "Location Code", "Location Name", "asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Reason":
                        SW.SWComSearch("SELECT distinct A.ReasonCode,a.ReasonName FROM Tbl_Reason A where ReasonType='Failure'", "Reason", "A.ReasonCode", "a.ReasonName", this, "where", "Reason Code", "Reason Name", "asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "EditTransNo":
                        SW.SWComSearch("Select Distinct TransNo,TransDate  from Tbl_DespatchVsInvoiceHd where 1=1", "EditTransNo", "TransNo", "TransDate", this, "where", "Trans No", "Trans Date", "desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "CustomerCode":
                        SW.SWComSearch("Select Distinct CustomerCode,CustomerName from DespatchVsInvoice where LocCode='" + TxtLocationCode.Text + "'", "CustomerCode", "CustomerCode", "CustomerName", this, "where", "CustomerCode", "CustomerName", "desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                  
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        CodeGen();
                        break;
                    case "Reason":
                        int CurRow = GridDespatchVsInvoice.RowSel;        
                        GridDespatchVsInvoice[CurRow, 11] = FrmView.listvar;
                        GridDespatchVsInvoice[CurRow, 12] = FrmView.ListSubVar;
                       
                    break;
                    case "EditTransNo":
                    TxtSTransNo.Text = FrmView.listvar;
                    break;

                    case "CustomerCode":
                    TxtCustomerCode.Text = FrmView.listvar;
                    TxtCustomerName.Text = FrmView.ListSubVar;
                    break;
                }
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            int Count = 0;
            int RowCount = GridDespatchVsInvoice.Rows.Count;
            int j = 0, i = 0;
            while (j < RowCount - 1)
            {
                if (Convert.ToString(GridDespatchVsInvoice[j + 1, 11]) !="")
                {
                    Count = Count + 1;
                    j = j + 1;
                }
                else
                {
                    j = j + 1;
                }
            }
            if (Count > 0)
            {
                while (i < RowCount - 1)
                {
                    if (Convert.ToString(GridDespatchVsInvoice[i + 1, 11]) == "")
                    {
                        GridDespatchVsInvoice.Rows.Remove(GridDespatchVsInvoice.Rows[i + 1]);
                        RowCount = GridDespatchVsInvoice.Rows.Count;
                        SW.SWRowHeaderNocomp(GridDespatchVsInvoice);
                    }
                    else
                    {
                        i = i + 1;
                    }
                }
            }
            else
            {
                MessageBox.Show("Choose Any one Reason for Failure");
                GridDespatchVsInvoice.Col = 12;
                return;
            }
            if (BtnSubmit.Text == "&Submit")
            {
                //CodeGen();
                StrAction = "Save";
            }
            else
            {
              
                    StrAction = "Update";
               
            }
            if ((SW.ValidateForm(this)))
            {
                if ((SW.SWFlxGridValidate(GridDespatchVsInvoice)))
                {
                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        ChangeRecord(StrAction);
                    }
                }
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            GridDespatchVsInvoice.Rows.Count = 1;
            //DisplayLock();
            SW.SWCntrlsClear(this);
        }

        private void GridDespatchVsInvoice_DoubleClick(object sender, EventArgs e)
        {
            if ((GridDespatchVsInvoice.MouseCol > 0) && (GridDespatchVsInvoice.MouseRow > 0))
            {
                Reason = SW.SWGet_Name("DespatchFailureReason", "Tbl_SalesSettingScreen", "1", "1");
                if (Reason == "Yes")
                {
                    if (GridDespatchVsInvoice.ColSel == 12)
                    {
                        Callsearch("Reason");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DespatchVsInvoice");
                        FrmV.ShowDialog(this);
                    }
                }
            }
        }

        private void GridDespatchVsInvoice_KeyDown(object sender, KeyEventArgs e)
        {
              int keyCode = (int)Keys.F1;
              if (e.KeyCode == Keys.Enter)
              {
                  e.SuppressKeyPress = true;
              }
              if ((int)e.KeyCode == keyCode)
              {
                   Reason = SW.SWGet_Name("DespatchFailureReason", "Tbl_SalesSettingScreen", "1", "1");
                   if (Reason == "Yes")
                   {
                       if (GridDespatchVsInvoice.ColSel == 12)
                       {
                           Callsearch("Reason");
                           SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DespatchVsInvoice");
                           FrmV.ShowDialog(this);
                       }
                   }
              }
        }

        private void GridDespatchVsInvoice_KeyPress(object sender, KeyPressEventArgs e)
        {
             Reason = SW.SWGet_Name("DespatchFailureReason", "Tbl_SalesSettingScreen", "1", "1");
             if (Reason == "Yes")
             {
                 if (GridDespatchVsInvoice.ColSel == 12)
                 {
                     if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                     {
                         Callsearch("Reason");
                         SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DespatchVsInvoice");
                         FrmV.ShowDialog(this);
                     }
                 }
             }
        }

        private void FillGrid()
         {
             GrdEditDespatchVsInvoice.Rows.Count = 1;
            DataTable DT = BL.SelectDespatchVsInvoice("", "", "", "FillGrid");
            if (DT.Rows.Count > 0)
            {
                for (int i = 0; i < DT.Rows.Count; i++)
                {
                    GrdEditDespatchVsInvoice.Rows.Add();
                    GrdEditDespatchVsInvoice[i + 1, 1] = DT.Rows[i]["TransNo"].ToString();
                    GrdEditDespatchVsInvoice[i + 1, 2] = Convert.ToDateTime(DT.Rows[i]["TransDate"]).ToString("dd/MM/yyyy");
                    GrdEditDespatchVsInvoice[i + 1, 3] = DT.Rows[i]["LocationCode"].ToString();
                    GrdEditDespatchVsInvoice[i + 1, 4] = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", DT.Rows[i]["LocationCode"].ToString());               
            
                }
                SW.SWRowHeaderNocomp(GrdEditDespatchVsInvoice);
            }
          }

        private void TxtSTransNo_TextChanged(object sender, EventArgs e)
        {
            GrdEditDespatchVsInvoice.Rows.Count = 1;
            DataTable DT = BL.SelectDespatchVsInvoice(TxtSTransNo.Text, "", "", "TextChanged");
            if (DT.Rows.Count > 0)
            {
                for (int i = 0; i < DT.Rows.Count; i++)
                {
                    GrdEditDespatchVsInvoice.Rows.Add();
                    GrdEditDespatchVsInvoice[i + 1, 1] = DT.Rows[i]["TransNo"].ToString();
                    GrdEditDespatchVsInvoice[i + 1, 2] = Convert.ToDateTime(DT.Rows[i]["TransDate"]).ToString("dd/MM/yyyy");
                    GrdEditDespatchVsInvoice[i + 1, 3] = DT.Rows[i]["LocationCode"].ToString();
                    GrdEditDespatchVsInvoice[i + 1, 4] = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", DT.Rows[i]["LocationCode"].ToString());
                }
                SW.SWRowHeaderNocomp(GrdEditDespatchVsInvoice);
            }
        }

        private void TxtSTransNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("EditTransNo");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DespatchVsInvoice");
            FrmV.ShowDialog(this);
        }

        private void TxtSTransNo_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("EditTransNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DespatchVsInvoice");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            }
            e.Handled = true;    
        }

        private void TxtSTransNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("EditTransNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DespatchVsInvoice");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;   
        }

        private void TxtSTransNo_Enter(object sender, EventArgs e)
        {
            LblEdit.Visible = true;
        }

        private void TxtSTransNo_Leave(object sender, EventArgs e)
        {
            LblEdit.Visible = false;
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            TxtSTransNo.Clear();
            FillGrid();
        }

        private void TblCtrlDespatchVsInvoice_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TblCtrlDespatchVsInvoice.SelectedTab.Text == "Edit")
                {

                    GridDespatchVsInvoice.Rows.Count = 1;
                    SW.SWCntrlsClear(this);
                    FillGrid();
                    CodeGen();

                }
                else if (TblCtrlDespatchVsInvoice.SelectedTab.Text == "Cancel")
                {

                    GridDespatchVsInvoice.Rows.Count = 1;
                    SW.SWCntrlsClear(this);
                    FillGrid();
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    CodeGen();
                    //TxtConsumables.Text = MdlAuto.StrUserName;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmDespatchVsInvoice_Load(object sender, EventArgs e)
        {
            CodeGen();
            //FillGrid();
            TxtTransDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            Reason = SW.SWGet_Name("DespatchFailureReason", "Tbl_SalesSettingScreen", "1", "1");
            if (Reason == "Yes")
            {
                GridDespatchVsInvoice.Cols[12].Visible = true;
                GridDespatchVsInvoice.Cols[11].Visible = false;
                GridDespatchVsInvoice.Cols[11].Width = 200;
            }
            else
            {
                GridDespatchVsInvoice.Cols[12].Visible = false;
                GridDespatchVsInvoice.Cols[11].Visible = true;
            }
        }

        private void GrdEditDespatchVsInvoice_MouseClick(object sender, MouseEventArgs e)
        {
            int CurrentRow = GrdEditDespatchVsInvoice.Row;
            if (GrdEditDespatchVsInvoice.MouseRow > 0)
            {
                if (GrdEditDespatchVsInvoice.ColSel == 5)
                {
                   // SW.SetFunctionalrights("Marketing", "Customer Enquiry");
                    StrAction = "Update";
                    BtnSubmit.Text = "&Update";
                    string sp = (Convert.ToString(GrdEditDespatchVsInvoice[CurrentRow, 1]));
                    string[] sps;
                    sps = sp.Split("/".ToCharArray());
                  
                    TxtTransNo.Text = Convert.ToString(GrdEditDespatchVsInvoice[CurrentRow, 1]).Substring(sps[0].Length - 5, 5);
                    TxtTransDate.Text = Convert.ToDateTime(Convert.ToString(GrdEditDespatchVsInvoice[CurrentRow, 2])).ToString("dd/MM/yyyy");
                    TxtLocationCode.Text = Convert.ToString(GrdEditDespatchVsInvoice[CurrentRow, 3]);
                    TxtLocationName.Text = Convert.ToString(GrdEditDespatchVsInvoice[CurrentRow, 4]);
                    TxtAccYear.Text = SW.SWGet_Name("AccYear", "Tbl_DespatchVsInvoiceHd", "TransNo", Convert.ToString(GrdEditDespatchVsInvoice[CurrentRow, 1]));
                    //DisplayHeaderTable(Convert.ToString(FlexEditEnquiry[CurrentRow, 1]));
                    DisplayDtTable(Convert.ToString(GrdEditDespatchVsInvoice[CurrentRow, 1]));
                    TblCtrlDespatchVsInvoice.SelectedTab = Add;
                   
                }
                else if (GrdEditDespatchVsInvoice.ColSel == 6)
                {
                  //  SW.SetFunctionalrights("Marketing", "Customer Enquiry");
                  
                       if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                               // CustEnquiry_Activated("", e);
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.SelectDespatchVsInvoice(Convert.ToString(GrdEditDespatchVsInvoice[CurrentRow, 1]), "", "", "Delete");
                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                if (StrDeleteErrorResult == "547")
                                {
                                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                }
                                else if (StrDeleteErrorResult == "No Error")
                                {
                                    MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    StrAction = "Save";
                                    SW.SWFormButtonStatus(this, "Save");    
                                    FillGrid();
                                    
                                }
                                else
                                {
                                    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                }
                            }                        
                }
            }
        }
        private void DisplayDtTable(String TransNo)
        {
            try
            {
                Reason = SW.SWGet_Name("DespatchFailureReason", "Tbl_SalesSettingScreen", "1", "1");
                if (Reason == "Yes")
                {
                    GridDespatchVsInvoice.Rows.Count = 1;
                    GridDespatchVsInvoice.Cols[12].Visible = true;
                    GridDespatchVsInvoice.Cols[11].Visible = false;
                    DataTable DT = new DataTable();
                    DT = BL.SelectDespatchVsInvoice(TransNo, "", "", "SelectDt");
                    if (DT.Rows.Count > 0)
                    {
                        for (int i = 0; i < DT.Rows.Count; i++)
                        {
                            GridDespatchVsInvoice.Rows.Add();
                            GridDespatchVsInvoice[i + 1, 1] = DT.Rows[i]["DespatchNo"].ToString();
                            GridDespatchVsInvoice[i + 1, 2] = Convert.ToDateTime(DT.Rows[i]["PlanDate"]).ToString("dd/MM/yyyy");
                            GridDespatchVsInvoice[i + 1, 3] = DT.Rows[i]["CustomerCode"].ToString();
                            GridDespatchVsInvoice[i + 1, 4] = DT.Rows[i]["CustomerName"].ToString();
                            GridDespatchVsInvoice[i + 1, 5] = DT.Rows[i]["PartNo"].ToString();
                            GridDespatchVsInvoice[i + 1, 6] = DT.Rows[i]["CustomerPartNo"].ToString();
                            GridDespatchVsInvoice[i + 1, 7] = DT.Rows[i]["ItemName"].ToString();
                            GridDespatchVsInvoice[i + 1, 8] = DT.Rows[i]["PlanQty"].ToString();
                            GridDespatchVsInvoice[i + 1, 9] = DT.Rows[i]["InvoiceQty"].ToString();
                            GridDespatchVsInvoice[i + 1, 10] = DT.Rows[i]["BalanceQty"].ToString();
                            GridDespatchVsInvoice[i + 1, 11] = DT.Rows[i]["ReasonCode"].ToString();
                            GridDespatchVsInvoice[i + 1, 12] = SW.SWGet_Name("ReasonName", "Tbl_Reason", "ReasonCode", DT.Rows[i]["ReasonCode"].ToString());
                        }
                        SW.SWRowHeaderNoComp(GridDespatchVsInvoice);
                    }
                }
                else
                {
                    GridDespatchVsInvoice.Rows.Count = 1;
                    GridDespatchVsInvoice.Cols[12].Visible = false;
                    GridDespatchVsInvoice.Cols[11].Visible = true;
                    DataTable DT = new DataTable();
                    DT = BL.SelectDespatchVsInvoice(TransNo, "", "", "SelectDt");
                    if (DT.Rows.Count > 0)
                    {
                        for (int i = 0; i < DT.Rows.Count; i++)
                        {
                            GridDespatchVsInvoice.Rows.Add();
                            GridDespatchVsInvoice[i + 1, 1] = DT.Rows[i]["DespatchNo"].ToString();
                            GridDespatchVsInvoice[i + 1, 2] = Convert.ToDateTime(DT.Rows[i]["PlanDate"]).ToString("dd/MM/yyyy");
                            GridDespatchVsInvoice[i + 1, 3] = DT.Rows[i]["CustomerCode"].ToString();
                            GridDespatchVsInvoice[i + 1, 4] = DT.Rows[i]["CustomerName"].ToString();
                            GridDespatchVsInvoice[i + 1, 5] = DT.Rows[i]["PartNo"].ToString();
                            GridDespatchVsInvoice[i + 1, 6] = DT.Rows[i]["CustomerPartNo"].ToString();
                            GridDespatchVsInvoice[i + 1, 7] = DT.Rows[i]["ItemName"].ToString();
                            GridDespatchVsInvoice[i + 1, 8] = DT.Rows[i]["PlanQty"].ToString();
                            GridDespatchVsInvoice[i + 1, 9] = DT.Rows[i]["InvoiceQty"].ToString();
                            GridDespatchVsInvoice[i + 1, 10] = DT.Rows[i]["BalanceQty"].ToString();
                            GridDespatchVsInvoice[i + 1, 11] = DT.Rows[i]["ReasonCode"].ToString();
                            //GridDespatchVsInvoice[i + 1, 12] = SW.SWGet_Name("ReasonName", "Tbl_Reason", "ReasonCode", DT.Rows[i]["ReasonCode"].ToString());
                        }
                        SW.SWRowHeaderNoComp(GridDespatchVsInvoice);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void GrdEditDespatchVsInvoice_AfterSort(object sender, SortColEventArgs e)
        {
            SW.SWRowHeaderNocomp(GrdEditDespatchVsInvoice);
            GrdEditDespatchVsInvoice.Select(1, 1);
        }

        private void Tbl_CustomerCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    Callsearch("CustomerCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DespatchVsInvoice");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Location Code Shoul Not Be Empty");
                    return;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Tbl_CustomerCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("CustomerCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DespatchVsInvoice");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        MessageBox.Show("Location Code Shoul Not Be Empty");
                        return;
                    }
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            }
            e.Handled = true; 
        }

        private void Tbl_CustomerCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                if (TxtLocationCode.Text != "")
                {
                    Callsearch("CustomerCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DespatchVsInvoice");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Location Code Shoul Not Be Empty");
                    return;
                }
            }
            e.Handled = true;   
        }
    }
}
