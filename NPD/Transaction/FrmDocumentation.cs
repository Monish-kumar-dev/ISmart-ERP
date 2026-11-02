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

namespace SWOT_MFG
{
    public partial class FrmDocumentation : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataTable Data1 = new DataTable();
        DataTable DataAllocate1 = new DataTable();
        String StrAction, RProcessNo;
        DataTable dt = new DataTable();
        int _intIncNo;
        String TmpInc;

        int i, IncNo;
        string ErrorResult, StrErrorResult;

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
        public FrmDocumentation()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            TxtPreparedBy.Text = MdlAuto.StrUserName;
        }

        private void FrmDocumentation_Load(object sender, EventArgs e)
        {
            try
            {
                GrdFill();

                SW.SWRowHeaderNocomp1(FlxGrdDoc);
                SW.SWRowHeaderNoComp(GrdEditDocumentation);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                //AutoGen();
                CodeGen();
                FillGrid();
                
                TxtLocationCode.Focus();
                FlxGrdDoc[0, 0] = "SI.No";
                FlxGrdDoc[1, 0] = "SI.No";
                FlxGrdDoc.Cols[0].AllowMerging = true;
                FlxGrdDoc.Cols[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                //FlxGrdDoc.Rows.Count = 1;
                FlxGrdDoc.Rows.Count = 2;
                FlxGrdDoc.Rows.Count = 3;
                TxtPreparedBy.Text = MdlAuto.StrUserName;
                SW.SWRowHeaderNocomp1(FlxGrdDoc);

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                //BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmDocumentation_FormClosing(object sender, FormClosingEventArgs e)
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
                    con.Close();
                    Environment.Exit(0);
                }
                //e.Cancel = true;
                // BtnCancel_Click("Cancel", e);
                //SW.SWFormButtonStatus(this, "Exit");
                //SW.SetFunctionalrights("TS", "Process Input");
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                // BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    FillGrid();
                    CodeGen();
                    //AutoGen();
                    TxtLocationCode.Focus();
                    TxtPreparedBy.Text = MdlAuto.StrUserName;
                    FlxGrdDoc.Rows.Count = 2;
                    FlxGrdDoc.Rows.Count = 3;
                    SW.SWRowHeaderNocomp1(FlxGrdDoc);
                    //GrdFill();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                //BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
            
        }
        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                _intIncNo = SW.SWGetMaxCode("Tbl_DocumentationHd", "IncNo", "LocationCode", "Accyear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                TxtEntryNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                TmpInc = Convert.ToString(String.Format("{0:D5}", _intIncNo));
                TxtEntryNo.Text = TmpInc.ToString();
                TxtEntryDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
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

            String com = TxtLocationCode.Text + TxtEntryNo.Text + '/' + TxtAccYear.Text;
            DataRow DRow = null;


            DtData.Columns.Add(new DataColumn("EntryNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("Requirements", typeof(String)));
            DtData.Columns.Add(new DataColumn("NewRequired", typeof(String)));
            DtData.Columns.Add(new DataColumn("TargetDate", typeof(String)));
            DtData.Columns.Add(new DataColumn("Responsibility", typeof(String)));
            DtData.Columns.Add(new DataColumn("CompDate", typeof(String)));
            DtData.Columns.Add(new DataColumn("Status", typeof(String)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(String)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));


            for (int i = 1; i < FlxGrdDoc.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["EntryNo"] = Convert.ToString(com);
                DRow["Requirements"] = Convert.ToString(FlxGrdDoc[i + 1, 1]);
                DRow["NewRequired"] = Convert.ToString(FlxGrdDoc[i + 1, 2]);
                DRow["TargetDate"] = Convert.ToString(FlxGrdDoc[i + 1, 3]);
                DRow["Responsibility"] = Convert.ToString(FlxGrdDoc[i + 1, 4]);
                DRow["CompDate"] = Convert.ToString(FlxGrdDoc[i + 1, 5]);
                DRow["Status"] = Convert.ToString(FlxGrdDoc[i + 1, 6]);
                DRow["Remarks"] = Convert.ToString(FlxGrdDoc[i + 1, 7]);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;


            }

            DtInsert = BL.InsertDocumentation(TxtLocationCode.Text, com.ToString(), TxtAccYear.Text, TxtCustomerCode.Text, TxtPartNo.Text, TmpInc, SWOT_MFG.MdlAuto.StrUserName,
                TxtEntryDate.Text, DtAllocate,FlagType,TxtPreparedBy.Text,TxtApprovedBy.Text);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                FlxGrdDoc.Rows.Count = 2;
                FlxGrdDoc.Rows.Count = 3;
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtLocationCode.Focus();
                FillGrid();
                CodeGen();
                TxtPreparedBy.Text = MdlAuto.StrUserName;
                //GrdFill();
                //FlxGrdDoc.Clear();

            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void FillGrid()
        {
            GrdEditDocumentation.Rows.Count = 1;
            DataSet DS = new DataSet();
            DS = BL.SelectDocumentation("", "EditFill");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdEditDocumentation.Rows.Add();
                    //GrdSProcessInput.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                    GrdEditDocumentation[i + 1, 1] = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                    GrdEditDocumentation[i + 1, 2] = DS.Tables[0].Rows[i]["PartNo"].ToString();
                    GrdEditDocumentation[i + 1, 3] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DS.Tables[0].Rows[i]["PartNo"].ToString());
                }
            }
            SW.SWRowHeaderNoComp(GrdEditDocumentation);
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                }
                else
                {
                    StrAction = "Update";
                }
                if (TxtLocationCode.Text == "")
                {
                    MessageBox.Show("Location Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtLocationCode.Focus();
                    return;
                }
                if (TxtPartNo.Text == "")
                {
                    MessageBox.Show("PartNo Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtPartNo.Focus();
                    return;
                }
                if (TxtCustomerCode.Text == "")
                {
                    MessageBox.Show("CustomerCode Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtCustomerCode.Focus();
                    return;
                }
                if (TxtEntryDate.Text == "")
                {
                    MessageBox.Show("EntryDate Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtEntryDate.Focus();
                    return;
                }
                else
                {
                    //if (SW.ValidateForm(this))
                    //{
                    if (SW.SWFlxGridValidate(FlxGrdDoc))
                    {
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                        }
                    }
                }
            }
            //}

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SWCntrlsClear(this);
                FillGrid();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
            SW.SWRowHeaderNoComp(GrdEditDocumentation);
        }

        public void DisplayHeaderTable(String EntryNo, String FlagType)
        {
            DataSet DS = new DataSet();
            DS = BL.SelectDocumentation(EntryNo, "SelectHd");
            if (DS.Tables[0].Rows.Count > 0)
            {
                
                TxtPartNo.Text = DS.Tables[0].Rows[0]["PartNo"].ToString();
                TxtPartName.Text = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DS.Tables[0].Rows[0]["PartNo"].ToString());
                TxtAccYear.Text = DS.Tables[0].Rows[0]["Accyear"].ToString();
                TxtCustomerCode.Text = DS.Tables[0].Rows[0]["CustomerCode"].ToString();
                TxtCustName.Text =SW.SWGet_Name("CustomerName","Tbl_CustomerHt","CustomerCode",DS.Tables[0].Rows[0]["CustomerCode"].ToString());
          
                if (Convert.ToString(DS.Tables[0].Rows[0]["EntryDt"]) == "")
                {
                    TxtEntryDate.Text = "";
                }
                else
                {
                    TxtEntryDate.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["EntryDt"]).ToString("dd/MM/yyyy");
                }
               
                TxtAccYear.Text = DS.Tables[0].Rows[0]["AccYear"].ToString();
                TxtLocationCode.Text = DS.Tables[0].Rows[0]["LocationCode"].ToString();
                TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                TxtPreparedBy.Text = DS.Tables[0].Rows[0]["PreparedBy"].ToString();
                TxtApprovedBy.Text = DS.Tables[0].Rows[0]["ApprovedBy"].ToString();

            }
        }

        public void DisplayDtTable(String EntryNo, String FlagType)
        {
            FlxGrdDoc.Rows.Count = 2;
            DataSet DS = new DataSet();
            DS = BL.SelectDocumentation(EntryNo, "SelectDt");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {

                for (int i = 0; i < row; i++)
                {
                    FlxGrdDoc.Rows.Add();
                    FlxGrdDoc[i + 2, 1] = DS.Tables[0].Rows[i]["Requirements"].ToString();
                    FlxGrdDoc[i + 2, 2] = DS.Tables[0].Rows[i]["NewRequired"].ToString();
                    
                    FlxGrdDoc[i + 2, 4] = DS.Tables[0].Rows[i]["Responsibility"].ToString();
                   
                    FlxGrdDoc[i + 2, 6] = DS.Tables[0].Rows[i]["Status"].ToString();
                    FlxGrdDoc[i + 2, 7] = DS.Tables[0].Rows[i]["Remarks"].ToString();

                    FlxGrdDoc[i + 2, 3] = Convert.ToDateTime(DS.Tables[0].Rows[0]["TargetDate"]).ToString("dd/MM/yyyy");

                    FlxGrdDoc[i + 2, 5] = Convert.ToDateTime(DS.Tables[0].Rows[0]["CompDate"]).ToString("dd/MM/yyyy");
                    



                    

                }
            }
            SW.SWRowHeaderNocomp1(FlxGrdDoc);

        }

        private void FrmDocumentation_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                //    Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsTIS", "Parent", "Process Input", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                // Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsTIS", "Parent", "Process Input", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp1 == "")
                {
                    MdlAuto.StrDelete = "0";
                }
                else
                {
                    MdlAuto.StrDelete = "1";
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdFill()
        {
            //FlxGrdDoc.Clear();
            FlxGrdDoc.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.Free;
            FlxGrdDoc.Rows[1].AllowMerging = true;
            FlxGrdDoc.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //FlxGrdDoc.Rows[2].AllowMerging = true;
            //FlxGrdDoc.Rows[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

            FlxGrdDoc.Cols[0].AllowMerging = true;
            FlxGrdDoc.Cols[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlxGrdDoc.Cols[1].AllowMerging = true;
            FlxGrdDoc.Cols[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlxGrdDoc.Cols[2].AllowMerging = true;
            FlxGrdDoc.Cols[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlxGrdDoc.Rows[0].AllowMerging = true;
            FlxGrdDoc.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
         

            //FlxGrdDoc.Cols[3].AllowMerging = true;
            //FlxGrdDoc.Cols[3].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //FlxGrdDoc.Cols[4].AllowMerging = true;
            //FlxGrdDoc.Cols[4].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //FlxGrdDoc.Cols[5].AllowMerging = true;
            //FlxGrdDoc.Cols[5].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //FlxGrdDoc.Cols[6].AllowMerging = true;
            //FlxGrdDoc.Cols[6].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlxGrdDoc.Cols[7].AllowMerging = true;
            FlxGrdDoc.Cols[7].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlxGrdDoc.Cols[8].AllowMerging = true;
            FlxGrdDoc.Cols[8].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
           




            FlxGrdDoc[0, 0] = "SI.No";
            FlxGrdDoc[1, 0] = "SI.No";
            FlxGrdDoc[0, 1] = "Requirements";
            FlxGrdDoc[1, 1] = "Requirements";
            FlxGrdDoc[0, 2] = "NewRequired";
            FlxGrdDoc[1, 2] = "NewRequired";
            FlxGrdDoc[0, 3] = "If Yes";
            FlxGrdDoc[0, 4] = "If Yes";
            FlxGrdDoc[0, 5] = "If Yes";
            FlxGrdDoc[0, 6] = "If Yes";
            FlxGrdDoc[0, 7] = "If No,Existing Ref / Remarks";
            FlxGrdDoc[1, 7] = "If No,Existing Ref / Remarks";
           
           
           
           


            FlxGrdDoc[1, 3] = "TargetDate";

            FlxGrdDoc[1, 4] = "Responsibility";

            FlxGrdDoc[1, 5] = "Date Of Completion";

            FlxGrdDoc[1, 6] = "Status";

            




        }

        private void TxtSEntryNo_TextAlignChanged(object sender, EventArgs e)
        {
            //try
            //{
            //    if (TxtSEntryNo.Text != "")
            //    {
            //        GrdEditDocumentation.Rows.Count = 1;
            //        DataSet DS = new DataSet();
            //        DS = BL.SelectDocumentation(TxtSEntryNo.Text, "SelectHd");
            //        int row = DS.Tables[0].Rows.Count;
            //        if (row > 0)
            //        {
            //            for (int i = 0; i < row; i++)
            //            {
            //                GrdEditDocumentation.Rows.Add();
            //                GrdEditDocumentation[i + 1, 1] = DS.Tables[0].Rows[i]["EntryNo"].ToString();
            //                GrdEditDocumentation[i + 1, 2] = DS.Tables[0].Rows[i]["PartNo"].ToString();
            //                GrdEditDocumentation[i + 1, 3] = SW.SWGet_Name("PartName", "Tbl_PartMaster", "PartNo", DS.Tables[0].Rows[i]["PartNo"].ToString());

            //            }
            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Location":

                        SW.SWComSearch("select distinct LocationCode,Locationname from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Part":
                        SW.SWComSearch("select distinct b.ItemCode,a.ItemName,b.CustomerCode,c.CustomerName from Tbl_ItemHd a, Tbl_NpdPartMaster b, Tbl_CustomerHt c where a.ItemCode=b.ItemCode and b.CustomerCode=c.CustomerCode and b.ItemCode not in (Select distinct d.PartNo from  Tbl_DocumentationHd d where b.ItemCode=d.PartNo)", "Part", "b.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerCode", "Customer Code", "c.CustomerName", "Customer Name", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Entry":
                        SW.SWComSearch("select distinct EntryNo,EntryDt from Tbl_DocumentationHd ", "Entry", "EntryNo", "EntryDt", this, "", "Entry No", "Entry Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    //case "Customer":
                    //    SW.SWComSearch("select distinct CustomerCode,CustomerName from Tbl_Customer", "Customer", "CustomerCode", "CustomerName", this, "", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //    break;

                    case "ApprovedBy":
                        SW.SWComSearch("select distinct EmployeeCode,EmployeeName from Tbl_EmployeeMaster ", "ApprovedBy", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        break;

                    case "Entry":
                        TxtSEntryNo.Text = FrmView.listvar;
                        break;
                    case "Part":
                        TxtPartNo.Text = FrmView.listvar;
                        TxtPartName.Text = FrmView.ListSubVar;
                        TxtCustomerCode.Text = FrmView.ListSubVar1;
                        TxtCustName.Text = FrmView.ListSubVar2;
                        break;
                    //case "Customer":
                    //    TxtCustomerCode.Text = FrmView.listvar;
                    //    TxtCustName.Text = FrmView.ListSubVar;
                    //    break;
                    case "ApprovedBy":
                        TxtApprovedBy.Text = FrmView.ListSubVar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Documentation");
                    FrmV.Show(this);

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
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Documentation");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    TxtLocationCode.ReadOnly = true;
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Documentation");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Part");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Documentation");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Part");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Documentation");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    TxtLocationCode.ReadOnly = true;
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Part");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Documentation");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustomerCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Customer");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Documentation");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustomerCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Customer");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Documentation");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustomerCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    TxtLocationCode.ReadOnly = true;
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Customer");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Documentation");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FlxGrdDoc_KeyDown(object sender, KeyEventArgs e)
        {

            if (e.KeyCode == Keys.F2)
            {
                if (FlxGrdDoc.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlxGrdDoc);
                    SW.SWRowHeaderNocomp1(FlxGrdDoc);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(FlxGrdDoc);
                SW.SWRowHeaderNocomp1(FlxGrdDoc);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlxGrdDoc, FlxGrdDoc.Cols.Count, 13);
                SW.SWRowHeaderNocomp1(FlxGrdDoc);
            }
        }

        private void GrdEditDocumentation_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                if (GrdEditDocumentation.MouseRow > 0)
                {
                    int CurrentRow = GrdEditDocumentation.Row;
                    if (CurrentRow >= 1)
                    {
                        if (Convert.ToString(GrdEditDocumentation[CurrentRow, 1]) != "" || Convert.ToString(GrdEditDocumentation[CurrentRow, 1]) != null)
                        {
                            if (GrdEditDocumentation.ColSel == 5)
                            {
                                SW.SetFunctionalrights("Marketing", "Customer Schedule");
                                //  MonthlySchedule_Activated("", e);
                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                string sp = Convert.ToString(GrdEditDocumentation[CurrentRow, 1]);
                                string[] sps;
                                sps = sp.Split("/".ToCharArray());
                                TxtEntryNo.Text = Convert.ToString(GrdEditDocumentation[CurrentRow, 1]).Substring(sps[0].Length - 5, 5);
                                //TxtSchAcc.Text = sps[1];
                                DisplayHeaderTable(sp, "SelectHd");
                                DisplayDtTable(sp, "SelectDt");

                                TbPotential.SelectedTab = Add;

                                SW.SWFormButtonStatus(this, "Update");

                                GrdEditDocumentation.Col = 1;
                                TxtPreparedBy.Text = MdlAuto.StrUserName;
                            }
                            else if (GrdEditDocumentation.ColSel == 6)
                            {

                                StrAction = "Delete";
                                GrdEditDocumentation.Col = 1;
                                string SchNo = Convert.ToString(GrdEditDocumentation[CurrentRow, 1]);
                                //string TblSchNo = SW.SWGet_Name("MonthSchNo", "Tbl_SchMonthHd", "MonthSchNo", SchNo);
                                //if (SchNo == TblSchNo)
                                //{
                                
                                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        String StrDeleteErrorResult;
                                        DataTable DeleteDtData = new DataTable();
                                        DeleteDtData = BL.DeleteDocumentation(Convert.ToString(GrdEditDocumentation[CurrentRow, 1]), "Delete");


                                            MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                            TxtEntryNo.Clear();
                                            FillGrid();
                                            //GrdEditDocumentation.Rows.Count = 1;
                                            //SW.SWCntrlsClear(this);
                                            StrAction = "Save";
                                            SW.SWFormButtonStatus(this, "Save");
                                            TxtPreparedBy.Text = MdlAuto.StrUserName;
                                            //GrdEditDocumentation.Rows.Count = 2;
                                            //int Row = GrdEditDocumentation.Row;
                                            

                                        }
                                      
                                    }

                                    
                                }
                            }

                        }
                    
               

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TbPotential_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbPotential.SelectedTab.Text == "Edit")
                {
                    SW.SWCntrlsClear(this);
                    //FlxGrdMeasureSysAnalysis.Rows.Count = 1;

                    CodeGen();
                    StrAction = "Save";
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    TxtPreparedBy.Text = MdlAuto.StrUserName;
                    //FlxGrdDoc.Rows.Count = 1;
                    FlxGrdDoc.Rows.Count = 2;
                    FlxGrdDoc.Rows.Count = 3;
                    SW.SWRowHeaderNocomp1(FlxGrdDoc);
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        SW.SWCntrlsClear(this);
                        //  FlxGrdMeasureSysAnalysis.Rows.Count = 1;
                        CodeGen();
                        ///AutoGen();
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        TxtPreparedBy.Text = MdlAuto.StrUserName;
                        //FlxGrdDoc.Rows.Count = 1;
                        FlxGrdDoc.Rows.Count = 2;
                        FlxGrdDoc.Rows.Count = 3;
                        SW.SWRowHeaderNocomp1(FlxGrdDoc);
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
            SW.SWRowHeaderNoComp(GrdEditDocumentation);
        }

        private void TxtSEntryNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Entry");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Documentation");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Entry");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Documentation");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryNo_KeyDown(object sender, KeyEventArgs e)
        {

            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    TxtLocationCode.ReadOnly = true;
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Entry");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Documentation");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSEntryNo.Text != "")
                {
                    GrdEditDocumentation.Rows.Count = 1;
                    DataSet DS = new DataSet();
                    DS = BL.SelectDocumentation(TxtSEntryNo.Text, "SelectHd");
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        for (int i = 0; i < row; i++)
                        {
                            GrdEditDocumentation.Rows.Add();
                            GrdEditDocumentation[i + 1, 1] = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                            GrdEditDocumentation[i + 1, 2] = DS.Tables[0].Rows[i]["PartNo"].ToString();
                            GrdEditDocumentation[i + 1, 3] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DS.Tables[0].Rows[i]["PartNo"].ToString());

                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
            SW.SWRowHeaderNoComp(GrdEditDocumentation);
        }

        private void TxtApprovedBy_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("ApprovedBy");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Documentation");
                FrmV.Show(this);


            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtApprovedBy_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("ApprovedBy");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Documentation");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

    }
}