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
    public partial class FrmPPAPCheckList : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult, TmpInc;
        int IncNo;
        int _intIncNo;
        DataTable dt = new DataTable();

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

        public FrmPPAPCheckList()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            txtpreparedBy.Text = MdlAuto.StrUserName;
        }

        private void FrmCharacteristicMatrix_Load(object sender, EventArgs e)
         {
            try
            {
                GrdFill();
            
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                //AutoGen();
                FillGrid();
                CodeGen();
                TxtLocationCode.Focus();
                SW.SWRowHeaderNocomp1(FlexGrdMatrix);
                FlexGrdMatrix[0, 0] = "SI.No";
                FlexGrdMatrix[1, 0] = "SI.No";
                FlexGrdMatrix.Cols[0].AllowMerging = true;
                FlexGrdMatrix.Cols[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                FlexGrdMatrix.Rows.Count = 3;
                txtpreparedBy.Text = MdlAuto.StrUserName;

                FlexGrdMatrix.Cols[0].Width = 70;
                FlexGrdMatrix.Cols[1].Width = 250;
                FlexGrdMatrix.Cols[2].Width = 250;
                FlexGrdMatrix.Cols[3].Width = 300;
                FlexGrdMatrix.Cols[4].Width = 300;
                FlexGrdMatrix.Cols[5].Width = 300;
                FlexGrdMatrix.Cols[6].Width = 300;
                FlexGrdMatrix.Cols[7].Width = 300;
               
           
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                //BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmCharacteristicMatrix_FormClosing(object sender, FormClosingEventArgs e)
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
                    FlexGrdMatrix.Rows.Fixed = 2;
                    FlexGrdMatrix.Rows.Count = 2;
                    FlexGrdMatrix.Rows.Count = 3;
                    
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    FillGrid();
                    CodeGen();
                    //AutoGen();
                    TxtLocationCode.Focus();
                    txtpreparedBy.Text = MdlAuto.StrUserName;
                    SW.SWRowHeaderNocomp1(FlexGrdMatrix);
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
                _intIncNo = SW.SWGetMaxCode("Tbl_PPAPCheckListHd", "IncNo", "LocationCode", "Accyear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                TxtEntryNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                TmpInc = Convert.ToString(String.Format("{0:D5}", _intIncNo));
                TxtEntryNo.Text = TmpInc.ToString();
                TxtEntryDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                txtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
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

           String com = TxtLocationCode.Text + TxtEntryNo.Text + '/' + txtAccYear.Text;
            DataRow DRow = null;
            
           
            DtData.Columns.Add(new DataColumn("EntryNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("Requirements", typeof(String)));
            DtData.Columns.Add(new DataColumn("PSWLevel", typeof(String)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(String)));
            DtData.Columns.Add(new DataColumn("PSWLevelS", typeof(String)));
            DtData.Columns.Add(new DataColumn("PSWLevelR", typeof(String)));
            DtData.Columns.Add(new DataColumn("PSWLevelNA", typeof(String)));
     
  
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));


            for (int i = 1; i < FlexGrdMatrix.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["EntryNo"] = Convert.ToString(com);


                DRow["Requirements"] = Convert.ToString(FlexGrdMatrix[i + 1, 1]);
                DRow["PSWLevelS"] = Convert.ToString(FlexGrdMatrix[i + 1, 2]);
                DRow["PSWLevelR"] = Convert.ToString(FlexGrdMatrix[i + 1, 3]);

                DRow["PSWLevelNA"] = Convert.ToString(FlexGrdMatrix[i + 1, 4]);
                DRow["Remarks"] = Convert.ToString(FlexGrdMatrix[i + 1, 5]);
              //  DRow[""] = Convert.ToString(FlexGrdMatrix[i + 1, 6]);

                DRow["SINO"] = Convert.ToInt32(i + 1);

                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
             
                
            }





            DtInsert = BL.InsertPPAP(com.ToString(), txtAccYear.Text, TxtEntryDate.Text, TxtModel.Text, TxtPartNo.Text, TxtPartName.Text,
                       DtAllocate, FlagType, TmpInc, TxtLocationCode.Text, SWOT_MFG.MdlAuto.StrUserName, TxtDrawingRev.Text, txtpreparedBy.Text, TxtApproved.Text);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                FlexGrdMatrix.Rows.Count = 2;
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtLocationCode.Focus();
                FillGrid();
                CodeGen();
                txtpreparedBy.Text = MdlAuto.StrUserName;
                //GrdFill();
                //FlexGrdMatrix.Clear();
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void FillGrid()
        {
            GrdSCharMatrix.Rows.Count = 1;
            DataSet DS = new DataSet();
            DS = BL.SelectPPAP("", "EditFill");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdSCharMatrix.Rows.Add();
                    //GrdSProcessInput.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                    GrdSCharMatrix[i + 1, 1] = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                    GrdSCharMatrix[i + 1, 2] = DS.Tables[0].Rows[i]["PartNo"].ToString();
                    GrdSCharMatrix[i + 1, 3] = DS.Tables[0].Rows[i]["PartName"].ToString();
                }
            }
            SW.SWRowHeaderNoComp(GrdSCharMatrix);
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
                }
                else
                {
                    if (SW.ValidateForm(this))
                       
                    {
                        if (SW.SWFlxGridValidate(FlexGrdMatrix))
                        {
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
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
        }

        private void GrdSCharMatrix_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            //try
            //{
            //    if (Convert.ToString(GrdSCharMatrix.CurrentRow.Cells[0].Value) != "")
            //    {
            //        if (GrdSCharMatrix.CurrentCell.ColumnIndex == 3)
            //        {
                     
            //            StrAction = "Update";
            //            BtnSubmit.Text = "&Update";
            //            string sp = (Convert.ToString(GrdSCharMatrix.CurrentRow.Cells[0].Value));
            //            string[] sps;
            //            sps = sp.Split("/".ToCharArray());
            //            TxtEntryNo.Text = sps[0].Substring(sps[0].Length - 5, 5);
            //            //TxtAccYear.Text = sps[1];
            //            DisplayHeaderTable(Convert.ToString(GrdSCharMatrix.CurrentRow.Cells[0].Value), "SelectHd");
            //            DisplayDtTable(Convert.ToString(GrdSCharMatrix.CurrentRow.Cells[0].Value),"SelectDt");

            //            TblCtrlTeamFeasb.SelectedTab = Add;

            //            SW.SWFormButtonStatus(this, "Update");
            //        }
            //        else if (GrdSCharMatrix.CurrentCell.ColumnIndex == 4)
            //        {
            //            //FrmProcessInput_Activated("", e);
            //            //if (MdlAuto.StrDelete == "0")
            //            //{
            //            //    MessageBox.Show("Delete not allow", CompanyName);
            //            //    return;
            //            //}

            //            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
            //            {
            //                String StrDeleteErrorResult;
            //                DataTable DeleteDtData = new DataTable();
            //                DeleteDtData = BL.DeleteCharMatrix(Convert.ToString(GrdSCharMatrix.CurrentRow.Cells[0].Value), "Delete");
            //                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
            //                if (StrDeleteErrorResult == "547")
            //                {
            //                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
            //                }
            //                else if (StrDeleteErrorResult == "No Error")
            //                {
            //                    MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
            //                    TxtSEntryNo.Clear();
            //                    FillGrid();
            //                }
            //                else
            //                {
            //                    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
            //                }
            //            }
            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        public void DisplayHeaderTable(String EntryNo,String FlagType)
        {
            DataSet DS = new DataSet();
            DS = BL.SelectPPAP(EntryNo, "SelectHd");
            if (DS.Tables[0].Rows.Count > 0)
            {
                if (Convert.ToString(DS.Tables[0].Rows[0]["EntryDate"]) == "")
                {
                    TxtEntryDate.Text = "";
                }
                else
                {
                    TxtEntryDate.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["EntryDate"]).ToString("dd/MM/yyyy");
                }
                txtAccYear.Text = DS.Tables[0].Rows[0]["AccYear"].ToString();
                TxtPartNo.Text = DS.Tables[0].Rows[0]["PartNo"].ToString();
                TxtPartName.Text = DS.Tables[0].Rows[0]["PartName"].ToString();
                TxtModel.Text = DS.Tables[0].Rows[0]["Model"].ToString();
                TxtDrawingRev.Text = DS.Tables[0].Rows[0]["DrawingRev"].ToString();
                TxtLocationCode.Text = DS.Tables[0].Rows[0]["LocationCode"].ToString();
                TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                txtpreparedBy.Text = DS.Tables[0].Rows[0]["PreparedBy"].ToString();
                TxtApproved.Text = DS.Tables[0].Rows[0]["ApprovedBy"].ToString();
                

            }
        }

        public void DisplayDtTable(String EntryNo,String FlagType)
        {
            FlexGrdMatrix.Rows.Count = 2;
            DataSet DS = new DataSet();
            DS = BL.SelectPPAP(EntryNo, "SelectDt");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {

                for (int i = 0; i < row ; i++)
                {
                    FlexGrdMatrix.Rows.Add();
                    FlexGrdMatrix[i + 2, 1] = DS.Tables[0].Rows[i]["Requirements"].ToString();
                   // FlexGrdMatrix[i + 2, 2] = DS.Tables[0].Rows[i]["PSWLevel"].ToString();
                    FlexGrdMatrix[i + 2, 2] = DS.Tables[0].Rows[i]["PSWLevelS"].ToString();
                    FlexGrdMatrix[i + 2, 3] = DS.Tables[0].Rows[i]["PSWLevelR"].ToString();
                    FlexGrdMatrix[i + 2, 4] = DS.Tables[0].Rows[i]["PSWLevelNA"].ToString();
                    FlexGrdMatrix[i + 2, 5] = DS.Tables[0].Rows[i]["Remarks"].ToString();
                    //FlexGrdMatrix[i + 2, 4] = DS.Tables[0].Rows[i]["OperationNo1"].ToString();
                    //FlexGrdMatrix[i + 2, 5] = DS.Tables[0].Rows[i]["OperationNo2"].ToString();
                    //FlexGrdMatrix[i + 2, 6] = DS.Tables[0].Rows[i]["OperationNo3"].ToString();
                    //FlexGrdMatrix[i + 2, 7] = DS.Tables[0].Rows[i]["OperationNo4"].ToString();
                    //FlexGrdMatrix[i + 2, 9] = DS.Tables[0].Rows[i]["OperationNo6"].ToString();
                    //FlexGrdMatrix[i + 2, 10] = DS.Tables[0].Rows[i]["OperationNo7"].ToString();

                }
                SW.SWRowHeaderNocomp1(FlexGrdMatrix);
            }
        }

        private void FrmCharacteristicMatrix_Activated(object sender, EventArgs e)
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
            //FlexGrdMatrix.Clear();
            FlexGrdMatrix.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.Free;
            FlexGrdMatrix.Rows[0].AllowMerging = true;
            FlexGrdMatrix.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexGrdMatrix.Rows[1].AllowMerging = true;
            FlexGrdMatrix.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexGrdMatrix.Rows[2].AllowMerging = true;
            FlexGrdMatrix.Rows[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

            FlexGrdMatrix.Cols[0].AllowMerging = true;
            FlexGrdMatrix.Cols[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexGrdMatrix.Cols[1].AllowMerging = true;
            FlexGrdMatrix.Cols[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //FlexGrdMatrix.Cols[2].AllowMerging = true;
            //FlexGrdMatrix.Cols[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
         
            //FlexGrdMatrix.Cols[3].AllowMerging = true;
          
            //FlexGrdMatrix.Cols[3].AllowMerging = true;
            //FlexGrdMatrix.Cols[3].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //FlexGrdMatrix.Cols[4].AllowMerging = true;
            //FlexGrdMatrix.Cols[4].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexGrdMatrix.Cols[5].AllowMerging = true;
            FlexGrdMatrix.Cols[5].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
           

            FlexGrdMatrix[0, 0] = "SI.No";
            FlexGrdMatrix[1, 0] = "SI.No";
            FlexGrdMatrix[0, 1] = "Requirement";
            FlexGrdMatrix[1, 1] = "Requirement";
           
            FlexGrdMatrix[0, 5] = "Remarks";
            FlexGrdMatrix[1, 5] = "Remarks";

            FlexGrdMatrix[0, 2] = "PSWLevel2";
            FlexGrdMatrix[0, 3] = "PSWLevel2";
            FlexGrdMatrix[0, 4] = "PSWLevel2";
            FlexGrdMatrix[1, 2] = "S";
            FlexGrdMatrix[1, 3] = "R";
            FlexGrdMatrix[1, 4] = "NA";
  
           
        }

        private void TxtSEntryNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSEntryNo.Text != "")
                {
                    GrdSCharMatrix.Rows.Count = 1;
                    DataSet DS = new DataSet();
                    DS = BL.SelectPPAP(TxtSEntryNo.Text, "SelectHd");
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        for (int i = 0; i < row; i++)
                        {
                            GrdSCharMatrix.Rows.Add();
                            GrdSCharMatrix[i + 1, 1] = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                            GrdSCharMatrix[i + 1, 2] = DS.Tables[0].Rows[i]["PartNo"].ToString();
                            GrdSCharMatrix[i + 1, 3] = DS.Tables[0].Rows[i]["PartName"].ToString();

                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Entry");
                      SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PPAPCheck");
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
                      SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PPAPCheck");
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
                        SW.SWComSearch("Select distinct b.ItemCode,a.ItemName,b.CustomerCode,c.CustomerName from Tbl_ItemHd a,Tbl_NpdPartMaster b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and b.CustomerCode=c.CustomerCode and b.ItemCode not in (select distinct d.PartNo from Tbl_PPAPCheckListHd d where b.ItemCode=d.PartNo)", "Part", "b.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerCode", "Customer Code", "c.CustomerName", "Customer Name", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Entry":
                        SW.SWComSearch("select distinct EntryNo,EntryDate from Tbl_PPAPCheckListHd ", "Entry", "EntryNo", "EntryDate", this, "", "Entry No", "Entry Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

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
                        break;
                    case "ApprovedBy":
                        TxtApproved.Text = FrmView.ListSubVar;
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
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PPAPCheck");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustcode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Customer");
                  SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PPAPCheck");
                FrmV.ShowDialog(this);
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
                Callsearch("Part");
                  SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PPAPCheck");
                FrmV.ShowDialog(this);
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
                      SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PPAPCheck");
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

        private void TxtCustcode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Customer");
                      SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PPAPCheck");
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

        private void TxtPartNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Part");
                      SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PPAPCheck");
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

        private void TblCtrlTeamFeasb_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TblCtrlTeamFeasb.SelectedTab.Text == "Edit")
                {
                    SW.SWCntrlsClear(this);
                    //FlxGrdMeasureSysAnalysis.Rows.Count = 1;

                    CodeGen();
                    StrAction = "Save";
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    txtpreparedBy.Text = MdlAuto.StrUserName;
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
                        txtpreparedBy.Text = MdlAuto.StrUserName;
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
            SW.SWRowHeaderNoComp(GrdSCharMatrix);
        }

        private void Add_Click(object sender, EventArgs e)
        {

        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {

        }

        private void GrdSCharMatrix_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                if (GrdSCharMatrix.MouseRow > 0)
                {
                    int CurrentRow = GrdSCharMatrix.Row;
                    if (CurrentRow >= 1)
                    {
                        if (Convert.ToString(GrdSCharMatrix[CurrentRow, 1]) != "" || Convert.ToString(GrdSCharMatrix[CurrentRow, 1]) != null)
                        {
                            if (GrdSCharMatrix.ColSel == 5)
                            {
                                SW.SetFunctionalrights("Marketing", "Customer Schedule");
                                //  MonthlySchedule_Activated("", e);
                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                string sp = Convert.ToString(GrdSCharMatrix[CurrentRow, 1]);
                                string[] sps;
                                sps = sp.Split("/".ToCharArray());
                                TxtEntryNo.Text = Convert.ToString(GrdSCharMatrix[CurrentRow, 1]).Substring(sps[0].Length - 5, 5);
                                //TxtSchAcc.Text = sps[1];
                                DisplayHeaderTable(sp, "SelectHd");
                                DisplayDtTable(sp, "SelectDt");

                                TblCtrlTeamFeasb.SelectedTab = Add;

                                SW.SWFormButtonStatus(this, "Update");

                                GrdSCharMatrix.Col = 1;
                                txtpreparedBy.Text = MdlAuto.StrUserName;
                            }
                            else if (GrdSCharMatrix.ColSel == 6)
                            {

                                StrAction = "Delete";
                                GrdSCharMatrix.Col = 1;
                                string SchNo = Convert.ToString(GrdSCharMatrix[CurrentRow, 1]);
                                //string TblSchNo = SW.SWGet_Name("MonthSchNo", "Tbl_SchMonthHd", "MonthSchNo", SchNo);
                                //if (SchNo == TblSchNo)
                                //{
                                //if (SW.ChkReverseData("This Schedule No", "Tbl_SchAmdHd", "MonthSchNo", Convert.ToString(GrdSCharMatrix[CurrentRow, 1]), "", "", "Schedule Amendment"))
                                //{
                                if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        String StrDeleteErrorResult;
                                        DataTable DeleteDtData = new DataTable();
                                        DeleteDtData = BL.DeletePPAP(Convert.ToString(GrdSCharMatrix[CurrentRow, 1]), "Delete");

                                        StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);

                                        MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                        GrdSCharMatrix.Rows.Count = 1;
                                        GrdSCharMatrix.Rows.Count = 2;
                                        SW.SWCntrlsClear(this);
                                        StrAction = "Save";
                                        SW.SWFormButtonStatus(this, "Save");
                                        FillGrid();
                                        txtpreparedBy.Text = MdlAuto.StrUserName;
                                            //int Row = FlexGrdMatrix.Row;
                                            //SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
                                            //DTP4.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));


                                       
                                    }

                                    //}
                                //}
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

        private void FlexGrdMatrix_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (FlexGrdMatrix.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlexGrdMatrix);
                    SW.SWRowHeaderNocomp1(FlexGrdMatrix);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(FlexGrdMatrix);
                SW.SWRowHeaderNocomp1(FlexGrdMatrix);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlexGrdMatrix, FlexGrdMatrix.Cols.Count, 13);
                SW.SWRowHeaderNocomp1(FlexGrdMatrix);
            }
        }

        private void BtnShowAll_Click_1(object sender, EventArgs e)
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
            SW.SWRowHeaderNoComp(GrdSCharMatrix);
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            //SFill();
        }

        //private void SFill()
        //{
        //    GrdSCharMatrix.Rows.Count = 1;
        //    DataSet DS = new DataSet();
        //    DS = BL.SelectPPAP(TxtSEntryNo.Text, "Get");
        //    int row = DS.Tables[0].Rows.Count;
        //    if (row > 0)
        //    {
        //        for (int i = 0; i < row; i++)
        //        {
        //            GrdSCharMatrix.Rows.Add();
        //            GrdSCharMatrix[i + 1, 1] = DS.Tables[0].Rows[i]["EntryNo"].ToString();
        //            GrdSCharMatrix[i + 1, 2] = DS.Tables[0].Rows[i]["EntryDate"].ToString();
        //            GrdSCharMatrix[i + 1, 3] = DS.Tables[0].Rows[i]["CustomerCode"].ToString();

        //        }
        //    }
        //    SW.SWRowHeaderNocomp(GrdSCharMatrix);

        //}

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                          SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PPAPCheck");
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustcode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Customer");
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Customer");
                          SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PPAPCheck");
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Part");
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Part");
                          SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PPAPCheck");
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryNo_Validated(object sender, EventArgs e)
        {

        }

        private void TxtSEntryNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Entry");
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Entry");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PPAPCheck");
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtApproved_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("ApprovedBy");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PPAPCheck");
                FrmV.Show(this);


            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtApproved_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("ApprovedBy");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PPAPCheck");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }
    }
}