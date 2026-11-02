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
    public partial class FrmBillOfMaterial : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult, StrTmpInc, ErrorResult;
        int IncNo;
        int _intIncNo;
        DataTable dt = new DataTable();
        DataSet dt1 = new DataSet();
        SqlConnection con;
        SqlCommand cmd;
        SqlDataReader TheReader;
        String FilePath = "";


        public FrmBillOfMaterial()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            TxtPreparedBy.Text = MdlAuto.StrUserName;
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


        protected void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                _intIncNo = SW.SWGetMaxCode("Tbl_NPDBOMHt", "IncNo", "", "Accyear", SWOT_MFG.MdlAuto.StrAccYear, "");
                TxtEntryNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                TxtEntryDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                SqlConnection con;
                con = SW.SwotConnection();
                DataSet DS = new DataSet();
                SqlDataAdapter SDA = new SqlDataAdapter("select Max(IncNo) IncNo from Tbl_NPDBOMHt where  AccYear='" + SWOT_MFG.MdlAuto.StrAccYear + "' ", con);
                SDA.Fill(DS, "Tbl_NPDBOMHt");
                if (DS.Tables[0].Rows.Count > 0)
                {
                    if (DS.Tables[0].Rows[0]["IncNo"] == DBNull.Value)
                    {
                        IncNo = 1;
                    }
                    else
                    {
                        IncNo = Convert.ToInt32(DS.Tables[0].Rows[0]["IncNo"].ToString()) + 1;
                    }
                }
                TxtEntryNo.Text = Convert.ToString(string.Format("{0:D5}", IncNo));
            }
        }

        public void Callsearch(string _strOpt)
        {

            switch (_strOpt)
            {
                case "Location":
                    SW.SWComSearch(" Select distinct LocationCode,LocationName from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                //case "Customer":
                //    SW.SWComSearch("select Distinct CustomerCode,CustomerName  From Tbl_Customer", "Customer", "CustomerCode", "CustomerName", this, "", "Customer Code", "Customer Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                //    break;

                case "SEntryNo":
                    SW.SWComSearch("Select distinct EntryNo,Accyear from Tbl_NPDBOMHt", "SEntryNo", "EntryNo", "Accyear", this, "", "Entry No", "Accyear", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "Description":
                    SW.SWComSearch("select distinct b.ItemCode,a.ItemName,b.CustomerCode,c.CustomerName from Tbl_ItemHd a, Tbl_NpdPartMaster b, Tbl_CustomerHt c where a.ItemCode=b.ItemCode and b.CustomerCode=c.CustomerCode and b.ItemCode not in (Select distinct d.PartNo from  Tbl_NPDBOMHt d where b.ItemCode=d.PartNo)", "Description", "b.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerCode", "Customer Code", "c.CustomerName", "Customer Name", "", "", "", "", "", "", "", 0, "");
                        break;
                case "ApprovedBy":
                        SW.SWComSearch("select distinct EmployeeCode,EmployeeName from Tbl_EmployeeMaster ", "ApprovedBy", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
            }
        }


        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            int selectedRow = FlexGrdNet.Row;
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Location":
                    TxtLocationCode.Text = FrmView.listvar;
                    TxtLocationName.Text = FrmView.ListSubVar;
                    break;
                case "Description":
                    TxtPartNo.Text = FrmView.listvar;
                    TxtPartName.Text = FrmView.ListSubVar;
                    TxtCustCode.Text = FrmView.ListSubVar1;
                    TxtCustName.Text = FrmView.ListSubVar2;
                    break;
                case "SEntryNo":
                    TxtSEntryNo.Text = FrmView.listvar;
                    break;

                case "ApprovedBy":
                    TxtApprovedBy.Text = FrmView.ListSubVar;
                    break;

              
              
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

        private void InsertTable(String FlagType)
        {
            if (StrAction == "Save")
            {
                CodeGen();
            }
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            string com = TxtEntryNo.Text + "/" + TxtAccYear.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("Description", typeof(string)));
            DtData.Columns.Add(new DataColumn("Planned", typeof(string)));
         
            DtData.Columns.Add(new DataColumn("Actual", typeof(string)));
            DtData.Columns.Add(new DataColumn("PlannedUom", typeof(string)));
            DtData.Columns.Add(new DataColumn("ActualUom", typeof(string)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(string)));
            

            for (int i = 1; i < FlexGrdNet.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["EntryNo"] = Convert.ToString(com);
                DRow["Description"] = Convert.ToString(FlexGrdNet[i + 1, 1]);
                DRow["Planned"] = Convert.ToString(FlexGrdNet[i + 1, 2]);
                DRow["Actual"] = Convert.ToString(FlexGrdNet[i + 1, 4]);
                DRow["PlannedUom"] = Convert.ToString(FlexGrdNet[i + 1, 3]);
                DRow["ActualUom"] = Convert.ToString(FlexGrdNet[i + 1, 5]);
                DRow["Remarks"] = Convert.ToString(FlexGrdNet[i + 1, 6]);
                
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            String IncNo1;

            IncNo1 = TxtEntryNo.Text.Substring(0, 5);

            DtInsert = BL.InsertBOMR(TxtLocationCode.Text, com.ToString(), TxtAccYear.Text, 
                TxtPartNo.Text, TxtPartName.Text,TxtPreparedBy.Text, IncNo1, SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), 
                FlagType, DtAllocate,TxtApprovedBy.Text,TxtCustCode.Text);

            StrErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                FlexGrdNet.Rows.Count = 2;
                FlexGrdNet.Rows.Count = 3;
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                CodeGen();
                TxtPreparedBy.Text = MdlAuto.StrUserName;
                //GrdFill();
                
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void BtnShow_Click(object sender, EventArgs e)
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

        private void FillGrid()
        {
            DataTable Filldt = new DataTable();
            FGrdEquipG.Rows.Count = 1;
            Filldt = BL.selectBOMD("",  "Fill");
            if (Filldt.Rows.Count > 0)
            {
                for (int i = 0; i < Filldt.Rows.Count; i++)
                {
                    FGrdEquipG.Rows.Add();

                    FGrdEquipG[i + 1, 1] = Filldt.Rows[i]["LocationCode"].ToString();
                    FGrdEquipG[i + 1, 2] = Filldt.Rows[i]["EntryNo"].ToString();
                    FGrdEquipG[i + 1, 3] = Convert.ToDateTime(Filldt.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                    FGrdEquipG[i + 1, 4] = Filldt.Rows[i]["PartNo"].ToString();
                    FGrdEquipG[i + 1, 5] = Filldt.Rows[i]["PartName"].ToString();
               

                }
            }
            SW.SWRowHeaderNoComp(FGrdEquipG);
        }

        public void DisplayHeaderTable(String EntryNo, String FlagType)
        {
            try
            {
                DataTable DS = new DataTable();
                DS = BL.selectBOMD( EntryNo, "SelectHd");
                if (DS.Rows.Count > 0)
                {
                    if (Convert.ToString(DS.Rows[0]["EntryDate"]) == "")
                    {
                        TxtEntryDate.Text = "";
                    }
                    else
                    {
                        TxtEntryDate.Text = (Convert.ToDateTime(DS.Rows[0]["EntryDate"]).ToString("dd/MM/yyyy"));
                    }
                    TxtPartNo.Text = DS.Rows[0]["PartNo"].ToString();
                    TxtPartName.Text = DS.Rows[0]["PartName"].ToString();
                    TxtLocationCode.Text = DS.Rows[0]["LocationCode"].ToString();
                    TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", DS.Rows[0]["LocationCode"].ToString());
                    TxtPreparedBy.Text = DS.Rows[0]["PreparedBy"].ToString();
                    TxtApprovedBy.Text = DS.Rows[0]["ApprovedBy"].ToString();
                    TxtCustCode.Text = DS.Rows[0]["CustCode"].ToString();
                    TxtCustName.Text = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", DS.Rows[0]["CustCode"].ToString());
                   

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDtTable(String EntryNo, String FlagType)
        {
            FlexGrdNet.Rows.Count = 2;
            DataTable DT = new DataTable();
            DT = BL.selectBOMD(EntryNo,"SelectDt");
            for (int i = 0; i < DT.Rows.Count; i++)
            {
                FlexGrdNet.Rows.Add();
                FlexGrdNet[i + 2, 1] = DT.Rows[i]["Description"].ToString();
                FlexGrdNet[i + 2, 2] = DT.Rows[i]["Planned"].ToString();

                FlexGrdNet[i + 2, 3] = DT.Rows[i]["PlannedUom"].ToString();
        
                FlexGrdNet[i + 2, 4] = DT.Rows[i]["Actual"].ToString();
                FlexGrdNet[i + 2, 5] = DT.Rows[i]["ActualUom"].ToString();
                FlexGrdNet[i + 2, 6] = DT.Rows[i]["Remarks"].ToString();
               // GrdFill();
                

            }


            SW.SWRowHeaderNocomp1(FlexGrdNet);
        }

        private void FGrdEquipG_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                int selectedRow = FGrdEquipG.Row;
                if (FGrdEquipG.MouseRow > 0)
                {
                    if (selectedRow >= 1)
                    {
                        if (Convert.ToString(FGrdEquipG[selectedRow, 1]) != "")
                        {
                            if (FGrdEquipG.ColSel == 6)
                            {

                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                string sp = (Convert.ToString(FGrdEquipG[selectedRow, 2]));
                                string[] sps;
                                sps = sp.Split("/".ToCharArray());
                                TxtEntryNo.Text = sps[0];
                                DisplayHeaderTable( Convert.ToString(FGrdEquipG[selectedRow, 2]),"SelectHd");
                                DisplayDtTable( Convert.ToString(FGrdEquipG[selectedRow, 2]),"SelectDt");
                                TbCtrlAPQP.SelectedTab = Add;
                                TxtPreparedBy.Text = MdlAuto.StrUserName;
                                SW.SWFormButtonStatus(this, "Update");
                                FGrdEquipG.Col = 1;
                               
                            }
                            else if (FGrdEquipG.ColSel == 7)
                            {
                                StrAction = "Delete";
                                string EntryNo = Convert.ToString(FGrdEquipG[selectedRow, 2]);
                                //string TblEntryNo = SW.SWGet_Name("EntryNo", "Tbl_BOMDHD", "EntryNo", EntryNo);

                                string TblEntryNo = SW.SWGet_Name("EntryNo", "Tbl_NPDBOMHt", "EntryNo", EntryNo);
                                if (EntryNo == TblEntryNo)
                                {
                               
                                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        String StrDeleteErrorResult;
                                        DataTable DeleteDtData = new DataTable();
                                        DeleteDtData = BL.DeleteBOMD( Convert.ToString(FGrdEquipG[selectedRow, 2]), "Delete");
                                        StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                        MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                        FGrdEquipG.Rows.Count = 1;
                                        FGrdEquipG.Rows.Count = 2;
                                        SW.SWCntrlsClear(this);
                                        StrAction = "Save";
                                        SW.SWFormButtonStatus(this, "Save");
                                        FillGrid();
                                        TxtPreparedBy.Text = MdlAuto.StrUserName;
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("This Entry Already Deleted", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    FillGrid();
                                    StrAction = "Save";
                                    SW.SWFormButtonStatus(this, "Save");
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

        private void ClearControl()
        {
           TxtEntryNo.Clear();
           TxtAccYear.Clear();
            
        }

        private void FrmNETG_Activated(object sender, EventArgs e)
        {
            String Temp = "";
            
            if (Temp == "")
            {
                MdlAuto.StrUpate = "1";
            }
            else
            {
                MdlAuto.StrUpate = "1";
            }
            String Temp1 = "";
            
            if (Temp1 == "")
            {
                MdlAuto.StrDelete = "1";
            }
            else
            {
                MdlAuto.StrDelete = "1";
            }
        }

        private void FrmNETG_FormClosing(object sender, FormClosingEventArgs e)
        {
            e.Cancel = true;
            SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");
        }

        private void FrmNETG_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar == 13)
            {
                SW.SWFormKeyPress(this, e.KeyChar);
            }
            SW.EscapeEvent(this, e);
        }

        private void button1_Click(object sender, EventArgs e)
        {
            TxtSEntryNo.Clear();
            
            
        }

        private void TxtSEntryNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SEntryNo");
                FrmView fv = new FrmView(this, "BOMD");
                fv.Show(this);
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
                Callsearch("Location");
                FrmView fv = new FrmView(this, "BOMD");
                fv.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustomerCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Customer");
                FrmView fv = new FrmView(this, "BOMD");
                fv.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOMD");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOMD");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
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
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("Customer");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOMD");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustomerCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Customer");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOMD");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtSEntryNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("SEntryNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOMD");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("SEntryNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOMD");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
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
                if (SW.ValidateForm(this))
                {
                    if (SW.SWFlxGridValidate(FlexGrdNet))
                    {
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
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
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                    TxtPreparedBy.Text = MdlAuto.StrUserName;
                    FlexGrdNet.Rows.Count = 2;
                    FlexGrdNet.Rows.Count = 3;
                    SW.SWRowHeaderNocomp1(FlexGrdNet);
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

        private void TbCtrlAPQP_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlAPQP.SelectedTab.Text == "Edit")
                {
                    
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    CodeGen();
                    TxtPreparedBy.Text = MdlAuto.StrUserName;
                    SW.SWRowHeaderNocomp1(FlexGrdNet);
                    //FlexGrdNet.Rows.Count = 1;
                    //FlexGrdNet.Rows.Count = 2;
                    //GrdFill();
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        CodeGen();
                        TxtPreparedBy.Text = MdlAuto.StrUserName;
                        //FlexGrdNet.Rows.Count = 1;
                        //FlexGrdNet.Rows.Count = 2;
                        SW.SWRowHeaderNocomp1(FlexGrdNet);
                        //GrdFill();
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
            SW.SWRowHeaderNoComp1(FGrdEquipG);
           
        }

        private void BtnGet_Click(object sender, EventArgs e)
        {
            FGrdEquipG.Rows.Count = 1;
            DataTable DS = new DataTable();
            DS = BL.selectBOMD( TxtSEntryNo.Text,"Get");
            int row = DS.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    FGrdEquipG.Rows.Add();
                    FGrdEquipG[i + 1, 1] = DS.Rows[i]["LocationCode"].ToString();
                    FGrdEquipG[i + 1, 2] = DS.Rows[i]["EntryNo"].ToString();
                    FGrdEquipG[i + 1, 3] = Convert.ToDateTime(DS.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                    FGrdEquipG[i + 1, 4] = DS.Rows[i]["PartNo"].ToString();
                    FGrdEquipG[i + 1, 5] = DS.Rows[i]["PartName"].ToString();
                    //FGrdEquipG[i + 1, 6] = DS.Rows[i]["CustCode"].ToString();
                    //FGrdEquipG[i + 1, 7] = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", DS.Rows[i]["CustCode"].ToString());
                }
            }
            SW.SWRowHeaderNocomp1(FGrdEquipG);
        }

        private void TxtPartNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Description");
                FrmView fv = new FrmView(this, "BOMD");
                fv.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Description");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOMD");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtPartNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("Description");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOMD");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        
        private void GrdFill()
        {
            //GrdFailMode.Clear();
            FlexGrdNet.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.Free;
            FlexGrdNet.Rows[1].AllowMerging = true;
            FlexGrdNet.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexGrdNet.Rows[2].AllowMerging = true;
            FlexGrdNet.Rows[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexGrdNet.Cols[0].AllowMerging = true;
            FlexGrdNet.Cols[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexGrdNet.Cols[1].AllowMerging = true;
            FlexGrdNet.Cols[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexGrdNet.Cols[2].AllowMerging = true;
            FlexGrdNet.Cols[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexGrdNet.Rows[0].AllowMerging = true;
            FlexGrdNet.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexGrdNet.Cols[3].AllowMerging = true;

            FlexGrdNet.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.Free;
            FlexGrdNet.Cols[0].AllowMerging = true;
            FlexGrdNet.Cols[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexGrdNet.Cols[6].AllowMerging = true;
            FlexGrdNet.Cols[6].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
          


            FlexGrdNet[0, 0] = "SI.No";
            FlexGrdNet[1, 0] = "SI.No";
            FlexGrdNet[0, 1] = "Description";
            FlexGrdNet[1, 1] = "Description";
            FlexGrdNet[0, 2] = "Planned";
            FlexGrdNet[0, 3] = "Planned";
            FlexGrdNet[0, 4] = "Actual";
            FlexGrdNet[0, 5] = "Actual";
            FlexGrdNet[1, 2] = "UOM";
            FlexGrdNet[1, 3] = "Qty";
            FlexGrdNet[1, 4] = "UOM";
            FlexGrdNet[1, 5] = "Qty";

            FlexGrdNet[0, 6] = "Remarks & Action Plan";
            FlexGrdNet[1, 6] = "Remarks & Action Plan";





        }

        private void FrmNETG_Load(object sender, EventArgs e)
        {
            try
            {
                GrdFill();
                SW.SWFormColor(this);
                TxtLocationCode.Focus();
                FillGrid();
                CodeGen();
               
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtLocationCode.Focus();
              
                FlexGrdNet[0, 0] = "SI.No";
                FlexGrdNet[1, 0] = "SI.No";
                FlexGrdNet.Cols[0].AllowMerging = true;
                //FlexGrdNet.Cols[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                //FlexGrdNet.Rows.Count = 2;
                FlexGrdNet.Rows.Count = 3;
                SW.SWRowHeaderNocomp(FGrdEquipG);
                SW.SWRowHeaderNocomp1(FlexGrdNet);
                TxtPreparedBy.Text = MdlAuto.StrUserName;
               

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FlexGrdNet_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (FlexGrdNet.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlexGrdNet);
                    SW.SWRowHeaderNocomp1(FlexGrdNet);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(FlexGrdNet);
                SW.SWRowHeaderNocomp1(FlexGrdNet);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlexGrdNet, FlexGrdNet.Cols.Count, 13);
                SW.SWRowHeaderNocomp1(FlexGrdNet);
            }
        }

        private void TxtApprovedBy_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("ApprovedBy");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOMD");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOMD");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtAccYear_TextChanged(object sender, EventArgs e)
        {

        }

        private void label4_Click(object sender, EventArgs e)
        {

        }

     
    }
}