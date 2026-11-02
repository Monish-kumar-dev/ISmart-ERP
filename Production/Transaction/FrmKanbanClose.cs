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
    public partial class FrmKanbanClose : Form
    {
        SWOTCommon SW = new SWOTCommon();
        SWOTCommonNew Sw = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        DataTable DtData2 = new DataTable();
        DataTable DtAllocate2 = new DataTable();
        DataRow DRowSl;

        public FrmKanbanClose()
        {
            InitializeComponent();
        }

        private void FrmReturnToStore_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWLabelColor(this);
                
                

                SW.SWGridColor(GrdType);
                SW.SWRowHeaderNo(GrdType);

                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                TxtCloseDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                TxtEntDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                DtData2 = new DataTable();
                DtData2.Columns.Add("EntryNo", typeof(String));
                DtData2.Columns.Add("InspNo", typeof(String));
                DtData2.Columns.Add("JobCardNo", typeof(String));
                DtData2.Columns.Add("MfgLocation", typeof(String));
                DtData2.Columns.Add("BatchNo", typeof(String));
                DtData2.Columns.Add("SerialNo", typeof(String));
                DtData2.Columns.Add("BSlNo", typeof(string));
                DtData2.Columns.Add("ProductCode", typeof(String));
                DtData2.Columns.Add("Accepted", typeof(int));
                DtData2.Columns.Add("SlNo", typeof(int));

                SW.SetFunctionalrights("Production", "Jobcard Close");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                TxtLocationCode.Focus();
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtlocationName);
                CodeGen();
                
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
                    
                   case "Location":
                        SW.SWComSearch("select distinct a.LocationCode,a.LocationName from Tbl_Location a,UserLocation b where a.LocationCode=b.LocationCode and b.UserName='" + MdlAuto.StrUserName + "'", "Location", "a.LocationCode", "a.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                   case "Kanban":
                        SW.SWComSearch("Select JobCardNo,JobCardDate,ItemCode,CustomerPartNo,ItemName,JobCardQty from KanbanClose Where LocationCode='" + TxtLocationCode.Text + "' and Accyear='" + SWOT_MFG.MdlAuto.StrAccYearNew + "'", "Kanban", "JobcardNo", "JobcardDate", this, "where", "Jobcard No", "Jobcard Date", "Asc", "ItemCode", "Item Code", "CustomerPartNo", "Customer PartNo", "ItemName", "Item Name", "JobCardQty", "JobCard Qty", "", "", "", 0, "");
                        break;

                   case "SLocation":
                        SW.SWComSearch("select distinct a.locationcode,b.LocationName from tbl_kanbanclosehd a,Tbl_Location b,UserLocation c where a.LocationCode=b.LocationCode and b.LocationCode=c.LocationCode and c.UserName='" + MdlAuto.StrUserName + "'", "SLocation", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                   case "EntrySNo":

                        string StrQry1 = "select distinct A.EntryNo,A.EntryDate from Tbl_KanBanCloseHd A where A.LocationCode = '" + TxtSLocCode.Text + "' and A.Accyear = '" + MdlAuto.StrAccYear + "'";

                            if (TxtSJobCard.Text != "")
                            {
                                StrQry1 = StrQry1 + " and a.KanBanNo='" + TxtSJobCard.Text + "'";
                            }

                            SW.SWComSearch(StrQry1, "EntrySNo", "A.EntryNo", "A.EntryDate", this, "where", "Entry No", "Entry Date", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        
                        break;

                   case "SJobCard":

                        string StrQry2 = "select distinct A.KanBanNo,A.KanBanDate from Tbl_KanBanCloseHd A where A.LocationCode = '" + TxtSLocCode.Text + "' and A.Accyear = '" + MdlAuto.StrAccYear + "'";

                        if (TxtSEntNo.Text != "")
                        {
                            StrQry2 = StrQry2 + " and a.EntryNo='" + TxtSEntNo.Text + "'";
                        }

                        SW.SWComSearch(StrQry2, "SJobCard", "A.KanBanNo", "A.KanBanDate", this, "where", "KanBan No", "KanBan Date", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");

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

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmitNew.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "KanbanClose");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            if (BtnSubmitNew.Text == "&Submit")
            {
                LblHp.Visible = true;
            }
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmitNew.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "KanbanClose");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmitNew.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "KanbanClose");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            LblHp.Visible = false;
            if (BtnSubmitNew.Text == "&Submit")
            {
                CodeGen();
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
                        TxtlocationName.Text = FrmView.ListSubVar;
                        CodeGen();     
                    
                        break;

                    case "Kanban":
                        TxtKanbanNo.Text = FrmView.listvar;
                        TxtKanbanDate.Text = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                        TxtFGItemCode.Text = FrmView.ListSubVar1;
                        TxtFGItemName.Text = FrmView.ListSubVar3;
                        TxtCustomerPartNo.Text=FrmView.ListSubVar2;
                        txtKanbanQty.Text = FrmView.ListSubVar4;
                        Fill(TxtKanbanNo.Text);
                        Fill1(TxtKanbanNo.Text);
                        break;

                    case "SLocation":
                        TxtSLocCode.Text = FrmView.listvar;
                        TxtSLocName.Text = FrmView.ListSubVar;
                        break;

                    case "EntrySNo":
                        TxtSEntNo.Text = FrmView.listvar;
                        break;

                    case "SJobCard":
                        TxtSJobCard.Text = FrmView.listvar;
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
        private void Fill(String Kanban)
        {

            DataTable dt = new DataTable();
            GrdSummary.Rows.Count = 1;
            dt = BL.SelectKanbanClose("FillStock", TxtEntNo.Text, MdlAuto.StrAccYear, TxtLocationCode.Text, TxtKanbanNo.Text, TxtFGItemCode.Text);
            if (dt.Rows.Count > 0)
            {
                int j = 0;
                for (int i = 0; i <= dt.Rows.Count - 1; i++)
                {

                    GrdSummary.Rows.Add();
                    GrdSummary[i + 1, 1] = dt.Rows[i]["ItemCode"].ToString();
                    GrdSummary[i + 1, 2] = dt.Rows[i]["ItemName"].ToString();
                    GrdSummary[i + 1, 3] = dt.Rows[i]["CustomerpartNo"].ToString();
                    GrdSummary[i + 1, 4] = dt.Rows[i]["Quantity"].ToString();
                    GrdSummary[i + 1, 5] = dt.Rows[i]["StkType"].ToString();
                   
                }
                SW.SWRowHeaderNocomp(GrdSummary);

            }

        }

        private void Fill1(String Kanban)
        {

            DataTable dt = new DataTable();
            c1FlexGrid1.Rows.Count = 1;
            dt = BL.SelectKanbanClose("SelectKanbanDt", TxtEntNo.Text, MdlAuto.StrAccYear, TxtLocationCode.Text, TxtKanbanNo.Text, TxtFGItemCode.Text);
            if (dt.Rows.Count > 0)
            {
                int j = 0;
                for (int i = 0; i <= dt.Rows.Count - 1; i++)
                {

                    c1FlexGrid1.Rows.Add();
                    c1FlexGrid1[i + 1, 1] = dt.Rows[i]["ItemCode"].ToString();
                    string a = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["ItemCode"].ToString());
                    string b = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["ItemCode"].ToString());
                    c1FlexGrid1[i + 1, 2] = a;
                    c1FlexGrid1[i + 1, 3] = b;
                    c1FlexGrid1[i + 1, 4] = dt.Rows[i]["Qty"].ToString();
                    //GrdSummary[i + 1, 5] = dt.Rows[i]["StkType"].ToString();

                }
                SW.SWRowHeaderNocomp(c1FlexGrid1);

            }

        }

        private void FrmReturnToStore_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Production", "Jobcard Close");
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

        private void FrmReturnToStore_KeyDown(object sender, KeyEventArgs e)
        {

        }

        private void FrmReturnToStore_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar == 13)
                {
                    SW.SWFormKeyPress(this, e.KeyChar);
                }
                SW.EscapeEvent(this, e);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmReturnToStore_Activated(object sender, EventArgs e)
        {
            String Temp = "";
            Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsSales", "Parent", "ReturnToStore", "MenuName", "Update", "Count", "2", "UserName", MdlAuto.StrUserName, "", "");
            if (Temp == "")
            {
                MdlAuto.StrUpate = "0";
            }
            else
            {
                MdlAuto.StrUpate = "1";
            }
            String Temp1 = "";
            Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsSales", "Parent", "ReturnToStore", "MenuName", "Delete", "Count", "2", "UserName", MdlAuto.StrUserName, "", "");
            if (Temp1 == "")
            {
                MdlAuto.StrDelete = "0";
            }
            else
            {
                MdlAuto.StrDelete = "1";
            }

        }

        private void GridRTS_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GridRTS);
        }

        private void GridRTS_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GridRTS);
        }

        public void ChangeRecord(String StrAction)
        {
            try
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
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void InsertTable(string FlagType)
        {
            if (StrAction == "Save")
            {
               CodeGenNew();
            }

            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            string com = TxtLocationCode.Text + TxtEntNo.Text + "/" + TxtAccYear.Text;

            //DataRow DRow = null;
            //DtData.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            //DtData.Columns.Add(new DataColumn("InspNo", typeof(string)));
            //DtData.Columns.Add(new DataColumn("ProductCode", typeof(string)));
            //DtData.Columns.Add(new DataColumn("JobCardNo", typeof(string)));
            //DtData.Columns.Add(new DataColumn("StockQty", typeof(string)));
            //DtData.Columns.Add(new DataColumn("ReturnQty", typeof(string)));
            //DtData.Columns.Add(new DataColumn("Uom", typeof(string)));
            //DtData.Columns.Add(new DataColumn("SINO", typeof(int)));




            DtInsert = BL.KanbanClose(TxtLocationCode.Text, Convert.ToDateTime(TxtCloseDate.Text).ToString("dd/MM/yyyy"), com.ToString(), TxtEntDate.Text,TxtKanbanNo.Text ,
            (Convert.ToDateTime(TxtKanbanDate.Text).ToString("dd/MM/yyyy")), TxtFGItemCode.Text, txtKanbanQty.Text, MdlAuto.StrUserName, TxtAccYear.Text, FlagType, TxtIncNo.Text);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("Entry No" + " " + TxtEntNo.Text.Substring(2, 4) + " " + "" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                //DtData2.Rows.Clear();
                //if (MessageBox.Show("Do You Want Print The Details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                //{
                    
                
                //}

                SW.SWCntrlsClear(this);
                //SW.SetFunctionalrights("Production", "Kanban Close");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtLocationCode.Focus();
                FillGrid();

                GrdSummary.Rows.Count = 1;
                c1FlexGrid1.Rows.Count = 1;
                TxtCloseDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                TxtEntDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                //DtData2.Rows.Clear();
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtlocationName);
                CodeGen();
               

            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void CodeGen()
        {
            if (BtnSubmitNew.Text == "&Submit")
            {
                if (TxtLocationCode.Text != "")
                {
                    DataTable DtInc = new DataTable();

                    TxtAccYear.Text = MdlAuto.StrAccYearNew;
                    DtInc = BL.SelectKanbanClose("MaxIncNo", TxtEntNo.Text, TxtAccYear.Text, TxtLocationCode.Text, "", "");
                    if (DtInc.Rows.Count > 0)
                    {
                        int inc = Convert.ToInt32(DtInc.Rows[0]["IncNo"]);
                        if (inc == 0)
                        {
                            TxtEntNo.Text = "KC0001";
                            TxtIncNo.Text = Convert.ToString(inc + 1);
                        }
                        else
                        {
                            TxtEntNo.Text = "KC" + Convert.ToString(String.Format("{0:D4}", inc + 1));
                            TxtIncNo.Text = Convert.ToString( inc + 1);
                        }
                    }
                    
                    TxtEntDate.Text =SW.SWDateNow().ToString("dd/MM/yyyy");
           
                }
            }
        }

        private void CodeGenNew()
        {
            if (BtnSubmitNew.Text == "&Submit")
            {
                if (TxtLocationCode.Text != "")
                {
                    DataTable DtInc = new DataTable();
                    DtInc = BL.SelectKanbanClose("MaxIncNo", TxtEntNo.Text, TxtAccYear.Text, TxtLocationCode.Text, "", "");
                    if (DtInc.Rows.Count > 0)
                    {
                        int inc = Convert.ToInt32(DtInc.Rows[0]["IncNo"]);
                        if (inc == 0)
                        {
                            TxtEntNo.Text = "KC0001";
                        }
                        else
                        {
                            TxtEntNo.Text = "KC" + Convert.ToString(String.Format("{0:D4}", inc + 1));
                        }
                    }

                  
                    
                    
                }
            }
        }
        private void FillGrid()
        {
            
            DataTable dt = new DataTable();
            GrdType.Rows.Clear();
            dt = BL.SelectKanbanClose("FillGrid", TxtEntNo.Text,MdlAuto.StrAccYear, TxtLocationCode.Text, TxtKanbanNo.Text, TxtFGItemCode.Text);
            if (dt.Rows.Count > 0)
            {
                GrdType.Rows.Clear();
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdType.Rows.Add();
                    GrdType.Rows[i].Cells[0].Value = dt.Rows[i]["EntryNo"].ToString();
                    GrdType.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                    GrdType.Rows[i].Cells[2].Value = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", dt.Rows[i]["LocationCode"].ToString());
                    GrdType.Rows[i].Cells[3].Value = dt.Rows[i]["KanBanNo"].ToString();
                    GrdType.Rows[i].Cells[4].Value = Convert.ToDateTime(dt.Rows[i]["KanBanDate"]).ToString("dd/MM/yyyy");
                }
                SW.SWRowHeaderNo(GrdType);
            }
            
        }

        private void FillGrid1()
        {

            DataTable dt = new DataTable();
            GrdType.Rows.Clear();
            dt = BL.SelectKanbanClose("FillGrid1", TxtSEntNo.Text, TxtAccYear.Text, TxtSLocCode.Text, TxtSJobCard.Text, txtProductCode.Text);
            if (dt.Rows.Count > 0)
            {
                GrdType.Rows.Clear();
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdType.Rows.Add();
                    GrdType.Rows[i].Cells[0].Value = dt.Rows[i]["EntryNo"].ToString();
                    GrdType.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                    GrdType.Rows[i].Cells[2].Value = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", dt.Rows[i]["LocationCode"].ToString());
                    GrdType.Rows[i].Cells[3].Value = dt.Rows[i]["KanBanNo"].ToString();
                    GrdType.Rows[i].Cells[4].Value = Convert.ToDateTime(dt.Rows[i]["KanBanDate"]).ToString("dd/MM/yyyy");
                    //GrdType.Rows[i].Cells[5].Value = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", dt.Rows[i]["LocationCode"].ToString());
                }
                SW.SWRowHeaderNo(GrdType);
            }

        }

        private void GrdRetToStore_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                //int SelectedRow = GrdRetToStore.Row;
                //if (GrdRetToStore.ColSel == 1)
                //{
                //    Callsearch("Product");
                //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "KanbanClose");
                //    FrmV.Show(this);
                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnCancelNew_Click(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Production", "Jobcard Close");
            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                SW.SWCntrlsClear(this);
                GrdSummary.Rows.Count = 1;
                c1FlexGrid1.Rows.Count = 1;
                DtData2.Rows.Clear();
              
                BtnSubmitNew.Text = "&Submit";
                StrAction = "Save";
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                FillGrid();
                TxtLocationCode.Focus();
                
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtlocationName);
                TxtCloseDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                TxtEntDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                CodeGen();
            }
        }

        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (tabControl1.SelectedTab.Text == "Edit")
                {
                    SW.SWCntrlsClear(this);
                    GrdType.Rows.Clear();
                    StrAction = "Save";
                    TxtSLocCode.Clear();
                    TxtSLocName.Clear();
                    TxtSJobCard.Clear();
                    CmbSType.SelectedIndex = -1;
                    TxtSEntNo.Clear();
                    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    TxtEntDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    TxtCloseDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    }
                    FillGrid();
                    SW.SetFunctionalrights("Production", "Jobcard Close");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                }
                else 
                {
                    if (StrAction == "Cancel")
                    {
                        SW.SWCntrlsClear(this);
                        FillGrid1();
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtlocationName);
                        CodeGen();
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDtTable(String EntryNo,String Type)
        {
            
            
        }



        public void DisplaySlNoTable(String EntryNo, String Type)
        {
            DtData2 = BL.SelectRetToStores("SelectSlNo",EntryNo,"", "","", "", "","","");
             
        }
        private void GrdType_Click(object sender, EventArgs e)
        {
            
        }

        private void GrdRetToStore_LeaveCell(object sender, EventArgs e)
        {
            //int SelectedRow = GrdRetToStore.RowSel;
            //if (SelectedRow >= 1)
            //{
            //    //if (Convert.ToString(GrdRetToStore[SelectedRow, 4]) != "" && Convert.ToString(GrdRetToStore[SelectedRow, 5]) != "")
            //    //{
            //        if (Convert.ToDouble(GrdRetToStore[SelectedRow, 5]) > Convert.ToDouble(GrdRetToStore[SelectedRow, 4]))
            //        {
            //            MessageBox.Show("Return qty Should Not be greater than Stock Qty", SW.strCompanyName);
            //            GrdRetToStore[SelectedRow, 5] = 0.00;
            //        }
            //    //}
            //}
        }

        private void TxtlocationName_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtlocationName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtEntNo_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtEntNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtAccYear_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtAccYear_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;

        }

        private void TxtSEntNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (!String.IsNullOrEmpty(TxtSLocCode.Text))
                {
                    Callsearch("EntrySNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "KanbanClose");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (!String.IsNullOrEmpty(TxtSLocCode.Text))
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("EntrySNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "KanbanClose");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (!String.IsNullOrEmpty(TxtSLocCode.Text))
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("EntrySNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "KanbanClose");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdRetToStore_KeyDown(object sender, KeyEventArgs e)
        {
            
        }

        private void BtnSubmitNew_Click(object sender, EventArgs e)
        {
            try
            {

                

                ////if (CboProductType.Text == "FG")
                ////{
                ////    if (ChkInnerQty() == false)
                ////    {
                ////        return;
                ////    }
                //// }

                int a = GrdSummary.Rows.Count;

                if (a > 1)
                {
                    MessageBox.Show("Stock available for this JobCard");
                    return;
                }

                string CloseDate = "";
                string EntryDate = "";
                if (TxtCloseDate.Text != "")
                {
                    CloseDate = Convert.ToDateTime(TxtCloseDate.Text).ToString("dd/MM/yyyy");
                }
                else
                {
                    MessageBox.Show("Close Date should not be empty");
                    return;
                }
                if (TxtEntDate.Text != "")
                {
                     EntryDate = Convert.ToDateTime(TxtEntDate.Text).ToString("dd/MM/yyyy");
                }
                else
                {
                    MessageBox.Show("Entry Date should not be empty");
                    return;
                   
                }

                DateTime CloseDate1 = Convert.ToDateTime(CloseDate);
                DateTime EntryDate1 = Convert.ToDateTime(EntryDate);

                if (CloseDate1 < EntryDate1)
                {
                    MessageBox.Show("Close Date should not be lesser than Entry Date");
                    return;
                }

                if (TxtKanbanNo.Text == "")
                {
                    MessageBox.Show("KanBan No should not be empty");
                    return;
                }
                if (TxtCloseDate.Text == "")
                {
                    MessageBox.Show("Close Date should not be empty");
                    return;
                }
                if (BtnSubmitNew.Text == "&Submit")
                {
                    StrAction = "Save";
                }
                else
                {
                     
                    
                    
                    StrAction = "Update";
                    
                    //string LocCode = SW.SWGet_Name("LocationCode", "Tbl_KanbanCloseHd", "EntryNo", Convert.ToString(GrdType.CurrentRow.Cells[0].Value).ToString());

                    //DataTable DtInc = new DataTable();
                    //DataTable DtMaxInc = new DataTable();

                    //DtInc = BL.SelectRetToStores("IncNo",TxtLocationCode.Text+""+TxtEntryNo.Text+"/"+TxtAccYear.Text,SWOT_MFG.MdlAuto.StrAccYearNew, LocCode, "", "","","","");
                    //DtMaxInc = BL.SelectRetToStores("MaxIncNo", TxtLocationCode.Text + "" + TxtEntryNo.Text + "/" + TxtAccYear.Text, SWOT_MFG.MdlAuto.StrAccYearNew, LocCode, "","", "","","");

                    //if (DtInc.Rows.Count > 0 && DtMaxInc.Rows.Count > 0)
                    //{
                    //    string VarInc = DtInc.Rows[0]["IncNo"].ToString();
                    //    string VarIncMax = DtMaxInc.Rows[0]["IncNo"].ToString();

                    //    if (VarInc != VarIncMax)
                    //    {
                    //        MessageBox.Show("Update not allow", CompanyName);
                    //        StrAction = "Update";
                    //        return;

                    //    }
                    //}
                    
                   
                }

                if (SW.ValidateForm(this))
                {
                    if (SW.ValidateForm(this))
                    {
                        //if (SW.SWGridValidate(GridBOM))
                        //{
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                            }

                        //}
                    }
                }

               
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSLocCode.Clear();
                TxtSLocName.Clear();
                TxtSJobCard.Clear();
                txtProductCode.Clear();
                CmbSType.SelectedIndex = -1;
                TxtSEntNo.Clear();
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                FillGrid();
                TxtSEntNo.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }             
        }

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            TxtEntDate.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
        }

        private void dateTimePicker1_KeyPress(object sender, KeyPressEventArgs e)
        {
            
        }

        private void TxtSEntNo_TextChanged(object sender, EventArgs e)
        {
               
        }

        private void GrdRetToStore_KeyPress(object sender, KeyPressEventArgs e)
        {
            //if (Convert.ToString(GrdRetToStore[SelectedRow, 4]) != "" && Convert.ToString(GrdRetToStore[SelectedRow, 5]) != "")
            //{
            //    if (Convert.ToDouble(GrdRetToStore[SelectedRow, 5]) > Convert.ToDouble(GrdRetToStore[SelectedRow, 4]))
            //    {
            //        MessageBox.Show("Return qty Should Not be greater than Stock Qty", SW.strCompanyName);
            //        GrdRetToStore[SelectedRow, 5] = 0.00;
            //    }
            //}
        }


  

        private void TxtEntDate_KeyPress(object sender, KeyPressEventArgs e)
        {
             //e.Handled = true;

            int keyascii = 0;
            keyascii = Convert.ToInt32(e.KeyChar);
            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
            {
                if (SW.SWDateChar(keyascii) != 0)
                {
                    e.Handled = true;
                    SW.SWDate(keyascii, TxtEntDate);
                }
                else
                {
                    e.Handled = true;
                }
            }
            else
            {
                e.Handled = false;
            }
        }

        private void CboProductType_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void CboProductType_SelectedValueChanged(object sender, EventArgs e)
        {
          

          
        }


        private void InnerDataDelMainSl(DataTable DT1,string InspNo, string JobCardNo)
        {
            try
            {
                string EntryNo = Convert.ToString(TxtLocationCode.Text + "" + TxtEntNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {

                        if (DtData2.Rows[j - 1]["EntryNo"].ToString() == EntryNo && DtData2.Rows[j - 1]["InspNo"].ToString() == InspNo && DtData2.Rows[j - 1]["JobCardNo"].ToString() == JobCardNo)
                        {
                            DtData2.Rows.Remove(DtData2.Rows[j - 1]);
                        }
                        j -= 1;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdRetToStore_DoubleClick(object sender, DataGridViewCellEventArgs e)
        {
           
        }

   


  

        private void BtnSlCancel_Click(object sender, EventArgs e)
        {
            GrdType.Rows.Clear();
         
            PnlMain.Visible = true;
        }

        private void GrdRetToStore_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
         

        }


        private void FillInnerGridSl(DataTable DataTab, string st,string JobCardNo,string PartCode)
        {
            

        }

        private void GrdRetToStore_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
          
        }

        private void GrdRetToStore_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            
        }

        private void GrdType_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
          
        }

        private void GrdType_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
           
        }

        private void TxtSlAccpQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        public void DisplayHdTable(string KanBanNo, string FlagType, string EntryNo)
        {
            try
            {
                DataTable Dt = new DataTable();
                Dt = BL.SelectKanbanClose(FlagType, EntryNo, MdlAuto.StrAccYear, "", KanBanNo, "");
                if (Dt.Rows.Count > 0)
                {
                    TxtLocationCode.Text = Dt.Rows[0]["LocationCode"].ToString();
                    TxtlocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", Dt.Rows[0]["LocationCode"].ToString());
                    //TxtEntNo.Text = Dt.Rows[0]["EntryNo"].ToString();
                    //TxtEntDate.Text = Convert.ToDateTime(Dt.Rows[0]["EntryDate"]).ToString("dd/MM/yyyy");
                    TxtCloseDate.Text = Convert.ToDateTime(Dt.Rows[0]["CloseDate"]).ToString("dd/MM/yyyy");
                    //TxtAccYear.Text = Dt.Rows[0]["Accyear"].ToString();
                    TxtKanbanNo.Text = Dt.Rows[0]["KanBanNo"].ToString();
                    TxtKanbanDate.Text = Convert.ToDateTime(Dt.Rows[0]["KanbanDate"]).ToString("dd/MM/yyyy");
                    TxtFGItemCode.Text = Dt.Rows[0]["ItemCode"].ToString();
                    TxtFGItemName.Text = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", Dt.Rows[0]["ItemCode"].ToString());
                    TxtCustomerPartNo.Text = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", Dt.Rows[0]["ItemCode"].ToString());
                    txtKanbanQty.Text = Dt.Rows[0]["KanBanQty"].ToString();

                   
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdType_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdType.CurrentRow.Cells[0].Value) != "" || Convert.ToString(GrdType.CurrentRow.Cells[0].Value) != null)
                {
                    if (GrdType.CurrentCell.ColumnIndex == 5)
                    {
                        StrAction = "Update";
                        BtnSubmitNew.Text = "&Update";
                        //SW.SetFunctionalrights("Production", "Kanban Close");
                        SW.SWFormButtonStatus(this, "Update");
                        
                        TxtLocationCode.Text = SW.SWGet_Name("LocationCode", "Tbl_KanbanCloseHd", "EntryNo", Convert.ToString(GrdType.CurrentRow.Cells[0].Value).ToString());
                        TxtlocationName.Text = Convert.ToString(GrdType.CurrentRow.Cells[2].Value);
                        string[] Entryno = Convert.ToString(GrdType.CurrentRow.Cells[0].Value).ToString().Split("/".ToCharArray());
                        TxtEntNo.Text = Entryno[0].Substring(TxtLocationCode.Text.Length); ;
                        TxtAccYear.Text = Entryno[1];
                        TxtEntDate.Text = Convert.ToDateTime(GrdType.CurrentRow.Cells[1].Value).ToString("dd/MM/yyyy");

                        DisplayHdTable(Convert.ToString(GrdType.CurrentRow.Cells[3].Value), "SelectHd", Convert.ToString(GrdType.CurrentRow.Cells[0].Value));
                        Fill(Convert.ToString(GrdType.CurrentRow.Cells[3].Value));
                        Fill1(Convert.ToString(GrdType.CurrentRow.Cells[3].Value));
                       
                        tabControl1.SelectedTab = Add;
                        TxtLocationCode.Focus();
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdType.CurrentCell.ColumnIndex == 6)
                    {
                        //SW.SetFunctionalrights("Production", "Kanban Close");
                        SW.SWFormButtonStatus(this, "Delete");

                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete Not Allowed", SW.strCompanyName);
                            return;
                        }
                      
                        
                        string LocCode = SW.SWGet_Name("LocationCode", "Tbl_KanbanCloseHd", "EntryNo", Convert.ToString(GrdType.CurrentRow.Cells[0].Value).ToString());
                     
                        DataTable DtInc = new DataTable();
                        DataTable DtMaxInc = new DataTable();

                        //DtInc = BL.SelectRetToStores("IncNo",Convert.ToString(GrdType.CurrentRow.Cells[0].Value),"",LocCode,"","","","","");
                        //DtMaxInc = BL.SelectRetToStores("MaxIncNo",Convert.ToString(GrdType.CurrentRow.Cells[0].Value),"",LocCode,"","","","","");

                        //if (DtInc.Rows.Count > 0 && DtMaxInc.Rows.Count > 0)
                        //{
                        //    string VarInc = DtInc.Rows[0]["IncNo"].ToString();
                        //    string VarIncMax = DtMaxInc.Rows[0]["IncNo"].ToString();

                        //    if (VarInc != VarIncMax)
                        //    {
                        //        MessageBox.Show("Delete not allow", CompanyName);
                        //        return;

                        //    }
                        //}

                         
                        
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            String IncNo = SW.SWGet_Name("IncNo", "Tbl_KanbanCloseHd", "EntryNo", Convert.ToString(GrdType.CurrentRow.Cells[0].Value));
                            DeleteDtData = BL.SelectKanbanClose("Delete", Convert.ToString(GrdType.CurrentRow.Cells[0].Value), TxtAccYear.Text, TxtSLocCode.Text, Convert.ToString(GrdType.CurrentRow.Cells[3].Value), txtProductCode.Text);
                            
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show("Entry No " + IncNo + " " + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                              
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void ChkSlAccQty_CheckedChanged(object sender, EventArgs e)
        {
            
        }

        private void GrdRetToStore_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
          
        }

        private void GrdSerialNo_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
           

        }


   

        private void CboProductType_SelectedIndexChanged(object sender, EventArgs e)
        {
           
        }

        private void TxtSLocName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SLocation");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "KanbanClose");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void TxtSLocName_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSLocName, LblEdit, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtSLocName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "KanbanClose");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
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

        private void TxtSLocName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "KanbanClose");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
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

        private void TxtSLocName_Leave(object sender, EventArgs e)
        {
            LblEdit.Visible = false;
        }

        private void TxtSLocName_TextChanged(object sender, EventArgs e)
        {
            
        }

        private void TxtFrom_Enter(object sender, EventArgs e)
        {
            try
            {
                LblSDate.Visible = false;
                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                            {
                                TxtFrom.Text = "";
                                TxtFrom.Focus();
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtFrom);
                        e.Handled = true;
                    }
                    else
                    {
                        e.Handled = true;
                    }
                }
                else
                {
                    e.Handled = false;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFrom_Leave(object sender, EventArgs e)
        {
            try
            {
                LblSDate.Visible = false;
                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                            {
                                TxtFrom.Text = "";
                                TxtFrom.Focus();
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFrom_TextChanged(object sender, EventArgs e)
        {
            FillGrid();
        }

        private void DTP5_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtFrom.Text != "")
                {
                    if (TxtTo.Text != "")
                    {
                        if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                        {
                            TxtFrom.Text = "";
                            TxtFrom.Focus();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP5_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtFrom.Text = Convert.ToDateTime(DTP5.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTo_Enter(object sender, EventArgs e)
        {
            try
            {
                LblSDate.Visible = false;
                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                            {
                                TxtFrom.Text = "";
                                TxtFrom.Focus();
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtTo);
                        e.Handled = true;
                    }
                    else
                    {
                        e.Handled = true;
                    }
                }
                else
                {
                    e.Handled = false;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTo_Leave(object sender, EventArgs e)
        {
            try
            {
                LblSDate.Visible = false;
                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                            {
                                TxtFrom.Text = "";
                                TxtFrom.Focus();
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTo_TextChanged(object sender, EventArgs e)
        {
           
        }

        private void DTP6_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtTo.Text != "")
                {
                    if (TxtFrom.Text != "")
                    {
                        if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text), "From Date") == false)
                        {
                            TxtTo.Text = "";
                            TxtTo.Focus();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP6_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtTo.Text = Convert.ToDateTime(DTP6.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSJobCard_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (!String.IsNullOrEmpty(TxtSLocCode.Text))
                {
                    Callsearch("SJobCard");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "KanbanClose");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void TxtSJobCard_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSJobCard, LblEdit, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtSJobCard_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (!String.IsNullOrEmpty(TxtSLocCode.Text))
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SJobCard");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "KanbanClose");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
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

        private void TxtSJobCard_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (!String.IsNullOrEmpty(TxtSLocCode.Text))
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("SJobCard");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "KanbanClose");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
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

        private void TxtSJobCard_Leave(object sender, EventArgs e)
        {
            LblEdit.Visible = false;
        }

        private void TxtSJobCard_TextChanged(object sender, EventArgs e)
        {
          
        }

        private void CmbSType_SelectedIndexChanged(object sender, EventArgs e)
        {
           
        }

        private void Edit_Click(object sender, EventArgs e)
        {

        }

        private void txtProductCode_TextChanged(object sender, EventArgs e)
        {
          
        }

        private void txtProductCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (!String.IsNullOrEmpty(TxtSLocCode.Text))
                {
                    Callsearch("ProductCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "KanbanClose");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            FillGrid1();
        }

        private void txtProductCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (!String.IsNullOrEmpty(TxtSLocCode.Text))
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("ProductCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "KanbanClose");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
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

        private void txtProductCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (!String.IsNullOrEmpty(TxtSLocCode.Text))
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ProductCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "KanbanClose");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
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

        private void GrdRetToStore_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            
        }

        private void GrdRetToStore_CellValidated(object sender, DataGridViewCellEventArgs e)
        {
            
        }

        private void CheckStockQtyItemWise(int Rowno)
        {
          
        }

        private void GrdType_Sorted(object sender, EventArgs e)
        {
            SW.SWRowHeaderNo(GrdType);
        }

        private void dateTimePicker2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtCloseDate.Text = Convert.ToDateTime(dateTimePicker2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void dateTimePicker1_ValueChanged_1(object sender, EventArgs e)
        {
            try
            {
                TxtEntDate.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtKanbanNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmitNew.Text == "&Submit")
                {
                    Callsearch("Kanban");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "KanbanClose");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtKanbanNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmitNew.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Kanban");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "KanbanClose");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtKanbanNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmitNew.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Kanban");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "KanbanClose");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void PnlMain_Paint(object sender, PaintEventArgs e)
        {

        }

        private void TxtCloseDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            int keyascii = 0;

            keyascii = Convert.ToInt32(e.KeyChar);
            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
            {
                if (SW.SWDateChar(keyascii) != 0)
                {
                    e.Handled = true;
                    SW.SWDate(keyascii, TxtCloseDate);
                }
                else
                {
                    e.Handled = true;
                }
            }
            else
            {
                e.Handled = false;
            }
        }
         
    }
}
