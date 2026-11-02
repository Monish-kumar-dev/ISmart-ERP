using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.IO;

namespace SWOT_MFG
{
    public partial class FrmNETG : Form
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


        public FrmNETG()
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
                _intIncNo = SW.SWGetMaxCode("Tbl_NETGHD", "IncNo", "", "Accyear", SWOT_MFG.MdlAuto.StrAccYear, "");
                TxtEntryNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                TxtEntryDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                SqlConnection con;
                con = SW.SwotConnection();
                DataSet DS = new DataSet();
                SqlDataAdapter SDA = new SqlDataAdapter("select Max(IncNo) IncNo from Tbl_NETGHD where  AccYear='" + SWOT_MFG.MdlAuto.StrAccYear + "' ", con);
                SDA.Fill(DS, "Tbl_NETGHD");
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
                    SW.SWComSearch("Select distinct EntryNo,Accyear from Tbl_NETGHD", "SEntryNo", "EntryNo", "Accyear", this, "", "Entry No", "Accyear", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "Part":
                    SW.SWComSearch("select distinct PartNo,PartName,CustomerCode,CustomerName from Tbl_NPDProcessInputHd where Partno not in (select distinct a.PartNo from Tbl_NETGHD a where PartNo=a.PartNo)", "Part", "PartNo", "PartName", this, "where", "Part No", "Part Name", "Asc", "CustomerCode", "Customer Code", "CustomerName", "Customer Name", "", "", "", "", "", "", "", 0, "");
                        break;

                case "Description":
                        SW.SWComSearch("select distinct a.Description from Tbl_DiesReqDt a,Tbl_NpdFeasibility b where a.EntryNo=b.EntryNo and b.PartNo='" + TxtPartNo.Text + "'", "Description", "Description", "", this, "where", "Description", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                case "TestEquipment":
                        SW.SWComSearch("select distinct a.ProcessesIdentified from Tbl_EquipReqDt a,Tbl_NpdFeasibility b where a.EntryNo=b.EntryNo and b.PartNo='" + TxtPartNo.Text + "'", "TestEquipment", "ProcessesIdentified", "", this, "where", "Processes Identified", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                case "Production":
                        SW.SWComSearch("select distinct a.ProcessesDescription from Tbl_ProductionCapacityDt a,Tbl_NpdFeasibility b where a.EntryNo=b.EntryNo and a.CapacityPerMachine3='No' and b.PartNo='" + TxtPartNo.Text + "'", "Production", "ProcessesDescription", "", this, "where", "Processes Description", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                case "Responsibilty":
                        SW.SWComSearch("select distinct a.Responsibilities from Tbl_NPDCFTDt a,Tbl_NPDCFTHd b where a.CFTNo=b.CFTNo and b.PartNo ='" + TxtPartNo.Text + "'", "Responsibilty", "Responsibilities", "", this, "where", "Responsibilities", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                    //FlexGrdNet.Rows.Add();
                    TxtLocationCode.Text = FrmView.listvar;
                    TxtLocationName.Text = FrmView.ListSubVar;
                    break;

                case "ApprovedBy":
                    //FlexGrdNet.Rows.Add();
                    TxtApprovedBy.Text = FrmView.ListSubVar;
                    break;

                case "Description":
                    FlexGrdNet[selectedRow, 2] = FrmView.listvar;
                    break;

                case "TestEquipment":
                    FlexGrdNet[selectedRow, 2] = FrmView.listvar;
                    break;


                case "Production":
                    FlexGrdNet[selectedRow, 2] = FrmView.listvar;
                    break;

                case "Responsibilty":
                    FlexGrdNet[selectedRow, 5] = FrmView.listvar;
                    break;

                case "SEntryNo":
                    TxtSEntryNo.Text = FrmView.listvar;
                 
                    break;

                case "Part":
                    TxtPartNo.Text = FrmView.listvar;
                    TxtPartName.Text = FrmView.ListSubVar;
                    TxtCustomerCode.Text = FrmView.ListSubVar1;
                    TxtCustomerName.Text = FrmView.ListSubVar2;
                    break;


                //case "Description":
                //    //TxtPartNo.Text = FrmView.listvar;
                //    //TxtPartName.Text = FrmView.ListSubVar;
                //    //break;

                //      int RowCount = FlexGrdNet.Rows.Count;
                //      if ((FlexGrdNet.Row + 1) == RowCount)
                //    {
                //        if (SW.SWFlexGridCheckReapted(FlexGrdNet, FrmView.listvar, 1))
                //        {
                //            RowCount = FlexGrdNet.Rows.Count;
                //            // GrdflxSCPO.Rows.Add();
                //            FlexGrdNet[RowCount - 1, 1] = FrmView.listvar;
                //            FlexGrdNet[RowCount - 1, 2] = FrmView.ListSubVar2;
                             
                //        }
                //        else
                //        {
                //            MessageBox.Show("This Description Already Exist", SW.strCompanyName);
                //        }
                //    }

                //    else
                //    {
                //        int selectedRow1 = FlexGrdNet.Row;
                //        if (SW.SWFlexGridCheckReapted(FlexGrdNet, FrmView.listvar, 1))
                //        {

                //            FlexGrdNet[selectedRow1, 1] = FrmView.listvar;
                //            FlexGrdNet[selectedRow1, 2] = FrmView.ListSubVar2;
                           
                //        }
                //        else
                //        {
                //            MessageBox.Show("This Description Already Exist", SW.strCompanyName);
                //        }
                //    }
                //      SW.SWRowHeaderNocomp(FlexGrdNet);

                    //break;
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
            DtData.Columns.Add(new DataColumn("NETGType", typeof(string)));
            DtData.Columns.Add(new DataColumn("Description", typeof(string)));
            DtData.Columns.Add(new DataColumn("Type", typeof(string)));
            DtData.Columns.Add(new DataColumn("TargetDate", typeof(string)));
            DtData.Columns.Add(new DataColumn("Responsibity", typeof(string)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(string)));

            for (int i = 0; i < FlexGrdNet.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["EntryNo"] = Convert.ToString(com);
                DRow["NETGType"] = Convert.ToString(FlexGrdNet[i + 1, 1]);
                DRow["Description"] = Convert.ToString(FlexGrdNet[i + 1, 2]);
                DRow["Type"] = Convert.ToString(FlexGrdNet[i + 1, 3]);
                DRow["TargetDate"] = Convert.ToString(FlexGrdNet[i + 1, 4]);
                DRow["Responsibity"] = Convert.ToString(FlexGrdNet[i + 1, 5]);
                DRow["Remarks"] = Convert.ToString(FlexGrdNet[i + 1, 6]);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            String IncNo1;

            IncNo1 = TxtEntryNo.Text.Substring(0, 5);

            DtInsert = BL.InsertNETG(TxtLocationCode.Text, com.ToString(), TxtAccYear.Text, TxtCustomerCode.Text, 
                TxtPartNo.Text, TxtPartName.Text,TxtApprovedBy.Text, IncNo1, SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), 
                FlagType, DtAllocate,TxtApprovedBy.Text);

            StrErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                FlexGrdNet.Rows.Count = 1;
                FlexGrdNet.Rows.Count = 2;
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("NPD", "NETG");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                CodeGen();
                TxtPreparedBy.Text = MdlAuto.StrUserName;
                // GrdDc.Rows.Count = 2;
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
            SW.SWRowHeaderNoComp(FGrdEquipG);
        }

        private void FillGrid()
        {
            DataTable Filldt = new DataTable();
            FGrdEquipG.Rows.Count = 1;

            Filldt = BL.selectNPDNETG("",  "Fill");


            // FlexGrdPurIndNo.Rows.Count = 1;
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
                    FGrdEquipG[i + 1, 6] = Filldt.Rows[i]["CustCode"].ToString();
                    FGrdEquipG[i + 1, 7] = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", Filldt.Rows[i]["CustCode"].ToString());
                 

                }
            }
            SW.SWRowHeaderNoComp(FGrdEquipG);
        }

        public void DisplayHeaderTable(String EntryNo, String FlagType)
        {
            try
            {
                DataTable DS = new DataTable();
                DS = BL.selectNPDNETG( EntryNo, "SelectHd");
                if (DS.Rows.Count > 0)
                {
                    //TxtEntryNo.Text = DS.Rows[0]["EntryNo"].ToString();
                    //TxtAccYear.Text = DS.Rows[0]["Accyear"].ToString();
                    if (Convert.ToString(DS.Rows[0]["EntryDate"]) == "")
                    {
                        TxtEntryDate.Text = "";
                    }
                    else
                    {
                        TxtEntryDate.Text = (Convert.ToDateTime(DS.Rows[0]["EntryDate"]).ToString("dd/MM/yyyy"));
                    }
                    TxtCustomerCode.Text = DS.Rows[0]["CustCode"].ToString();
                    TxtCustomerName.Text = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", DS.Rows[0]["CustCode"].ToString());
                    TxtPartNo.Text = DS.Rows[0]["PartNo"].ToString();
                    TxtPartName.Text = DS.Rows[0]["PartName"].ToString();
                    TxtLocationCode.Text = DS.Rows[0]["LocationCode"].ToString();
                    TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", DS.Rows[0]["LocationCode"].ToString());
                    TxtApprovedBy.Text = DS.Rows[0]["PreparedBy"].ToString();
                   

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDtTable(String EntryNo, String FlagType)
        {

            DataTable DT = new DataTable();
            FGrdEquipG.Rows.Count = 1;
            DT = BL.selectNPDNETG(EntryNo,"SelectDt");
            for (int i = 0; i < DT.Rows.Count; i++)
            {
                FlexGrdNet.Rows.Add();
                FlexGrdNet[i + 1, 1] = DT.Rows[i]["Type"].ToString();
                FlexGrdNet[i + 1, 2] = DT.Rows[i]["Description"].ToString();
                FlexGrdNet[i + 1, 3] = DT.Rows[i]["Type"].ToString();
                FlexGrdNet[i + 1, 4] = DT.Rows[i]["TargetDate"].ToString();
                FlexGrdNet[i + 1, 5] = DT.Rows[i]["Responsibity"].ToString();
                FlexGrdNet[i + 1, 6] = DT.Rows[i]["Remarks"].ToString();

            }


            SW.SWRowHeaderNocomp(FlexGrdNet);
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
                            if (FGrdEquipG.ColSel == 8)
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
                                
                                SW.SWFormButtonStatus(this, "Update");
                                TxtPreparedBy.Text = MdlAuto.StrUserName;
                            }
                            else if (FGrdEquipG.ColSel == 9)
                            {
                                StrAction = "Delete";
                                string EntryNo = Convert.ToString(FGrdEquipG[selectedRow, 2]);
                                string TblEntryNo = SW.SWGet_Name("EntryNo", "Tbl_NETGHD", "EntryNo", EntryNo);
                                if (EntryNo == TblEntryNo)
                                {
                                //    //if (SW.ChkReverseData("This DC No", "Tbl_InvoiceDt1", "DCNo", Convert.ToString(FlexGrdEAPQP[selectedRow, 1]), "", "", "Invoice"))
                                    // {
                                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        String StrDeleteErrorResult;
                                        DataTable DeleteDtData = new DataTable();
                                        DeleteDtData = BL.DeleteNPDNETG( Convert.ToString(FGrdEquipG[selectedRow, 2]), "Delete");
                                        StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);

                                        MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                        //DtData.Rows.Clear();
                                        FGrdEquipG.Rows.Count = 1;
                                        FGrdEquipG.Rows.Count = 2;
                                        SW.SWCntrlsClear(this);
                                        StrAction = "Save";
                                        SW.SWFormButtonStatus(this, "Save");
                                        FillGrid();
                                        TxtPreparedBy.Text = MdlAuto.StrUserName;

                                    }
                                    //}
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
                FrmView fv = new FrmView(this, "NETG");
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
                FrmView fv = new FrmView(this, "NETG");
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
            //try
            //{
            //    Callsearch("Customer");
            //    FrmView fv = new FrmView(this, "NETG");
            //    fv.Show(this);
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NETG");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NETG");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NETG");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NETG");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NETG");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NETG");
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
                    SW.SetFunctionalrights("NPD", "NETG");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    FlexGrdNet.Rows.Count = 1;
                    FlexGrdNet.Rows.Count = 2;
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                    SW.SWRowHeaderNocomp(FlexGrdNet);
                    TxtPreparedBy.Text = MdlAuto.StrUserName;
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
                    FlexGrdNet.Rows.Count = 1;
                    SW.SWCntrlsClear(this);
                    SW.SetFunctionalrights("NPD", "NETG");
                    StrAction = "Save";
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    CodeGen();
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        FlexGrdNet.Rows.Count =  1;
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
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
            SW.SWRowHeaderNoComp(FGrdEquipG);
           
        }

        private void FlexGrdNet_DoubleClick(object sender, EventArgs e)
        {
            int selectedRow = FlexGrdNet.Row;


            if (FlexGrdNet.ColSel == 2)
            {
                if (Convert.ToString(FlexGrdNet[selectedRow, 1]) == "Tools")
                {

                    FlexGrdNet.Cols[2].AllowEditing = false;
                    Callsearch("Description");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NETG");
                    FrmV.Show(this);
                }

                else if (Convert.ToString(FlexGrdNet[selectedRow, 1]) == "Test Equipment")
                {

                    FlexGrdNet.Cols[2].AllowEditing = false;
                    Callsearch("TestEquipment");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NETG");
                    FrmV.Show(this);
                }

                else if (Convert.ToString(FlexGrdNet[selectedRow, 1]) == "Production Capacity")
                {

                    FlexGrdNet.Cols[2].AllowEditing = false;
                    Callsearch("Production");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NETG");
                    FrmV.Show(this);
                }

                else
                {
                    FlexGrdNet.Cols[2].AllowEditing = true;
                }
            }

            if (FlexGrdNet.ColSel == 5)
            {
                Callsearch("Responsibilty");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NETG");
                FrmV.Show(this);
            }
                
              
        }

        private void FlexGrdNet_KeyDown(object sender, KeyEventArgs e)
        {
            int selectedRow = FlexGrdNet.Row;

            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
            }
            if (e.KeyCode == Keys.F1)
            {
                if (FlexGrdNet.ColSel == 2)
                {
                    if (Convert.ToString(FlexGrdNet[selectedRow, 1]) == "Tools")
                    {

                        FlexGrdNet.Cols[2].AllowEditing = false;
                        Callsearch("Description");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NETG");
                        FrmV.Show(this);
                    }

                    else if (Convert.ToString(FlexGrdNet[selectedRow, 1]) == "Test Equipment")
                    {

                        FlexGrdNet.Cols[2].AllowEditing = false;
                        Callsearch("TestEquipment");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NETG");
                        FrmV.Show(this);
                    }

                    else if (Convert.ToString(FlexGrdNet[selectedRow, 1]) == "Production Capacity")
                    {

                        FlexGrdNet.Cols[2].AllowEditing = false;
                        Callsearch("Production");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NETG");
                        FrmV.Show(this);
                    }

                    else
                    {
                        FlexGrdNet.Cols[2].AllowEditing = true;
                    }
                }

                if (FlexGrdNet.ColSel == 5)
                {
                    Callsearch("Responsibilty");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NETG");
                    FrmV.Show(this);
                }
            }
            if (e.KeyCode == Keys.F2)
            {
                if (FlexGrdNet.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlexGrdNet);
                    SW.SWRowHeaderNocomp(FlexGrdNet);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(FlexGrdNet);
                SW.SWRowHeaderNocomp(FlexGrdNet);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlexGrdNet, FlexGrdNet.Cols.Count, 13);
                SW.SWRowHeaderNocomp(FlexGrdNet);
            }
        }

        private void BtnGet_Click(object sender, EventArgs e)
        {
            FGrdEquipG.Rows.Count = 1;

            DataTable DS = new DataTable();
            DS = BL.selectNPDNETG( TxtSEntryNo.Text,"Get");
            int row = DS.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    FGrdEquipG.Rows.Add();
                    // FlexAppotEdit[i + 1, 0] = DS.Rows[i]["RowNumber"].ToString();
                    FGrdEquipG[i + 1, 1] = DS.Rows[i]["LocationCode"].ToString();
                    FGrdEquipG[i + 1, 2] = DS.Rows[i]["EntryNo"].ToString();
                    FGrdEquipG[i + 1, 3] = Convert.ToDateTime(DS.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                    FGrdEquipG[i + 1, 4] = DS.Rows[i]["PartNo"].ToString();
                    FGrdEquipG[i + 1, 5] = DS.Rows[i]["PartName"].ToString();
                    FGrdEquipG[i + 1, 6] = DS.Rows[i]["CustCode"].ToString();
                    FGrdEquipG[i + 1, 7] = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", DS.Rows[i]["CustCode"].ToString());
                }
            }
            SW.SWRowHeaderNocomp(FGrdEquipG);
        }

        private void TxtPartNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Part");
                FrmView fv = new FrmView(this, "NETG");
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
                Callsearch("Part");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NETG");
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
                    Callsearch("Part");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NETG");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmNETG_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                TxtLocationCode.Focus();
                CodeGen();
                SW.SWRowHeaderNocomp(FlexGrdNet);
                SW.SWRowHeaderNocomp(FlexGrdNet);
                SW.SetFunctionalrights("NPD", "NETG");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                // FillGrid();
                TxtLocationCode.Focus();
                FlexGrdNet.Rows.Count = 2;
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

        private void TxtApprovedBy_DoubleClick(object sender, EventArgs e)
        {

            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("ApprovedBy");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NETG");
                    FrmV.Show(this);

                }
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NETG");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void label2_Click(object sender, EventArgs e)
        {

        }

        private void FlexGrdNet_Click(object sender, EventArgs e)
        {
            
        }

        private void TxtApprovedBy_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ApprovedBy");
                    FrmView fv = new FrmView(this, "NETG");
                    fv.Show(this);
                }
                e.Handled = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

     
    }
}