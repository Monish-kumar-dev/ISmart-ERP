using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;
using System.Data.OleDb;
using System.IO;
using System.Data.SqlClient;
namespace SWOT_MFG
{
    public partial class FrmPV : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        DbLayer db = new DbLayer();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        int _intIncNo;
        String TmpInc;
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;
        SqlCommand cmd;
        DataTable dt = new DataTable();
        DataTable DtInsert = new DataTable();
        DataTable DtData1 = new DataTable();
        DataTable DtData = new DataTable();
        DataRow DRow1;
        DataRow DRow3;
        SqlDataAdapter sda;
        SqlDataReader dr;

        public FrmPV()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            TxtPreparedName.Text = MdlAuto.StrUserName;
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

        private void CodeGen()
        {
            _intIncNo = SW.SWGetMaxCode("Tbl_NPDPVHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
            TxtPlanNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
            dateTimePicker3.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
            TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
            TxtIncMat.Text = TxtPlanNo.Text;
        }

        public void ChangeRecord(String StrAction)
        {
            try
            {
                String Type = "";
                if (StrAction == "Save")
                {
                    Type = "Insert";
                    InsertTable(Type);
                }
                else if (StrAction == "Update")
                {
                    Type = "Update";
                    InsertTable(Type);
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
                CodeGen();
            }

            int chk1 = 0;
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataTable DtData1 = new DataTable();
            DataTable DtAllocate1 = new DataTable();
            DataTable DtData2 = new DataTable();
            DataTable DtAllocate2 = new DataTable();
            DataTable DtData3 = new DataTable();
            DataTable DtAllocate3 = new DataTable();
            string com = TxtLocationCode.Text + TxtPlanNo.Text + '/' + TxtAccYear.Text;

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("PVRNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("Description", typeof(string)));
            DtData.Columns.Add(new DataColumn("ProcessDesc1", typeof(string)));
            DtData.Columns.Add(new DataColumn("ProcessDesc2", typeof(string)));
            DtData.Columns.Add(new DataColumn("ProcessDesc3", typeof(string)));
            DtData.Columns.Add(new DataColumn("ProcessDesc4", typeof(string)));
            DtData.Columns.Add(new DataColumn("ProcessDesc5", typeof(string)));
            DtData.Columns.Add(new DataColumn("ProcessDesc6", typeof(string)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(String)));

            for (int i = 1; i < FGrdPVProcess.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["PVRNo"] = com.ToString();
                DRow["Description"] = Convert.ToString(FGrdPVProcess[i + 1, 1]);
                DRow["ProcessDesc1"] = Convert.ToString(FGrdPVProcess[i + 1, 2]);
                DRow["ProcessDesc2"] = Convert.ToString(FGrdPVProcess[i + 1, 3]);
                DRow["ProcessDesc3"] = Convert.ToString(FGrdPVProcess[i + 1, 4]);
                DRow["ProcessDesc4"] = Convert.ToString(FGrdPVProcess[i + 1, 5]);
                DRow["ProcessDesc5"] = Convert.ToString(FGrdPVProcess[i + 1, 6]);
                DRow["ProcessDesc6"] = Convert.ToString(FGrdPVProcess[i + 1, 7]);
                DRow["Remarks"] = Convert.ToString(FGrdPVProcess[i + 1, 8]);
                //DRow["SINo"] = Convert.ToInt32(i + 1);

                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }
            //SW.SWRowHeaderNocomp(FlexGrdCustEnquiry);

            DataRow DRow1 = null;
            DtData1.Columns.Add(new DataColumn("PVRNo", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Description", typeof(string)));
            DtData1.Columns.Add(new DataColumn("GeneralDesc1", typeof(string)));
            DtData1.Columns.Add(new DataColumn("GeneralDesc2", typeof(string)));
            DtData1.Columns.Add(new DataColumn("GeneralDesc3", typeof(string)));
            DtData1.Columns.Add(new DataColumn("GeneralDesc4", typeof(string)));
            DtData1.Columns.Add(new DataColumn("GeneralDesc5", typeof(string)));
            DtData1.Columns.Add(new DataColumn("GeneralDesc6", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Remarks", typeof(String)));

            for (int i = 1; i < FGrdPVGeneral.Rows.Count - 1; i++)
            {
                DRow1 = DtData1.NewRow();
                DRow1["PVRNo"] = com.ToString();
                DRow1["Description"] = Convert.ToString(FGrdPVGeneral[i + 1, 1]);
                DRow1["GeneralDesc1"] = Convert.ToString(FGrdPVGeneral[i + 1, 2]);
                DRow1["GeneralDesc2"] = Convert.ToString(FGrdPVGeneral[i + 1, 3]);
                DRow1["GeneralDesc3"] = Convert.ToString(FGrdPVGeneral[i + 1, 4]);
                DRow1["GeneralDesc4"] = Convert.ToString(FGrdPVGeneral[i + 1, 5]);
                DRow1["GeneralDesc5"] = Convert.ToString(FGrdPVGeneral[i + 1, 6]);
                DRow1["GeneralDesc6"] = Convert.ToString(FGrdPVGeneral[i + 1, 7]);
                DRow1["Remarks"] = Convert.ToString(FGrdPVGeneral[i + 1, 8]);
                //DRow1["SINo"] = Convert.ToInt32(i + 1);

                DtData1.Rows.Add(DRow1);
                DtAllocate1 = DtData1;
            }

            DataRow DRow2 = null;
            DtData2.Columns.Add(new DataColumn("PVRNo", typeof(string)));
            DtData2.Columns.Add(new DataColumn("Description", typeof(string)));
            DtData2.Columns.Add(new DataColumn("ToolDesc1", typeof(string)));
            DtData2.Columns.Add(new DataColumn("ToolDesc2", typeof(string)));
            DtData2.Columns.Add(new DataColumn("ToolDesc3", typeof(string)));
            DtData2.Columns.Add(new DataColumn("ToolDesc4", typeof(string)));
            DtData2.Columns.Add(new DataColumn("ToolDesc5", typeof(string)));
            DtData2.Columns.Add(new DataColumn("ToolDesc6", typeof(string)));
            DtData2.Columns.Add(new DataColumn("Remarks", typeof(String)));

            for (int i = 1; i < FGrdPVTool.Rows.Count - 1; i++)
            {
                DRow2 = DtData2.NewRow();
                DRow2["PVRNo"] = com.ToString();
                DRow2["Description"] = Convert.ToString(FGrdPVTool[i + 1, 1]);
                DRow2["ToolDesc1"] = Convert.ToString(FGrdPVTool[i + 1, 2]);
                DRow2["ToolDesc2"] = Convert.ToString(FGrdPVTool[i + 1, 3]);
                DRow2["ToolDesc3"] = Convert.ToString(FGrdPVTool[i + 1, 4]);
                DRow2["ToolDesc4"] = Convert.ToString(FGrdPVTool[i + 1, 5]);
                DRow2["ToolDesc5"] = Convert.ToString(FGrdPVTool[i + 1, 6]);
                DRow2["ToolDesc6"] = Convert.ToString(FGrdPVTool[i + 1, 7]);
                DRow2["Remarks"] = Convert.ToString(FGrdPVTool[i + 1, 8]);
                //DRow2["SINo"] = Convert.ToInt32(i + 1);

                DtData2.Rows.Add(DRow2);
                DtAllocate2 = DtData2;
            }

            DataRow DRow3 = null;
            DtData3.Columns.Add(new DataColumn("PVRNo", typeof(string)));
            DtData3.Columns.Add(new DataColumn("Description", typeof(string)));
            DtData3.Columns.Add(new DataColumn("Target", typeof(string)));
            DtData3.Columns.Add(new DataColumn("Basis", typeof(string)));
            DtData3.Columns.Add(new DataColumn("Remaks", typeof(string)));

            for (int i = 0; i < FlxGrdStudy.Rows.Count - 1; i++)
            {
                DRow3 = DtData3.NewRow();
                DRow3["PVRNo"] = com.ToString();
                DRow3["Description"] = Convert.ToString(FlxGrdStudy[i + 1, 1]);
                DRow3["Target"] = Convert.ToString(FlxGrdStudy[i + 1, 2]);
                DRow3["Basis"] = Convert.ToString(FlxGrdStudy[i + 1, 3]);
                DRow3["Remaks"] = Convert.ToString(FlxGrdStudy[i + 1, 4]);
               
                //DRow2["SINo"] = Convert.ToInt32(i + 1);

                DtData3.Rows.Add(DRow3);
                DtAllocate3 = DtData3;
            }



            DtInsert = BL.InsertPV(TxtLocationCode.Text, com.ToString(), dateTimePicker3.Text, TxtPlanNo.Text, TxtAccYear.Text, TxtCustCode.Text, TxtPartNo.Text,
                TxtProcessCode.Text, TxtProcessName.Text, TxtMachineCode.Text, TxtMachineName.Text,
            TxtProductRequire.Text, TxtToolNo.Text, TxtConculation.Text, TxtValidatedName.Text, TxtPreparedName.Text, TxtCheckedName.Text, TxtPVRemarks.Text,
             FlagType,  SWOT_MFG.MdlAuto.StrUserName, DtAllocate, DtAllocate1, DtAllocate2, DtAllocate3, comboBox1.Text);

            //Error Status
            ErrorResult = BL.checkErrorinDatatable(DtInsert);

            if (ErrorResult == "No Error")
            {
                MessageBox.Show("" + "'" + TxtPlanNo.Text + "'" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                FGrdPVProcess.Rows.Count = 1;
                FGrdPVTool.Rows.Count = 1;
                FGrdPVGeneral.Rows.Count = 1;
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Marketing", "Customer Enquiry");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid("FillGrid");
                dateTimePicker3.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                FlexEditPLCP.Rows.Count = 2;
                TxtLocationCode.Focus();
                TxtPreparedName.Text = MdlAuto.StrUserName;
                CodeGen();
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }

        }


        private void FillGrid(string Event)
        {
            DataSet DS = new DataSet();

            if (Event == "FillGrid")
            {
                FlexEditPLCP.Rows.Count = 1;

                DS = BL.SelectPV("", "FillGrid");
                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        FlexEditPLCP.Rows.Add();
                        //GrdSProcessInput.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                        FlexEditPLCP[i + 1, 1] = DS.Tables[0].Rows[i]["PVRNo"].ToString();
                        FlexEditPLCP[i + 1, 2] = DS.Tables[0].Rows[i]["PVRDate"].ToString();
                        FlexEditPLCP[i + 1, 3] = DS.Tables[0].Rows[i]["CustomerCode"].ToString();
                    }
                }
            }
            SW.SWRowHeaderNoComp(FlexEditPLCP);
        }

        private void SFill()
        {
            FlexEditPLCP.Rows.Count = 1;
            DataSet DS = new DataSet();
            DS = BL.SelectPV(TxtSEnquiryNo.Text, "Get");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    FlexEditPLCP.Rows.Add();
                    FlexEditPLCP[i + 1, 1] = DS.Tables[0].Rows[i]["PVRNo"].ToString();
                    FlexEditPLCP[i + 1, 2] = DS.Tables[0].Rows[i]["PVRDate"].ToString();
                    FlexEditPLCP[i + 1, 3] = DS.Tables[0].Rows[i]["CustomerCode"].ToString();

                }
            }
            SW.SWRowHeaderNocomp(FlexEditPLCP);

        }

        public void Callsearch(string _strOpt)
        {

            switch (_strOpt)
            {
                case "Location":
                    SW.SWComSearch("NPD_Callsearch", "LOCATION", "Location", "", "", "", "", "", "", "", "", "");
                    break;
                //case "Customer":

                //    SW.SWComSearch("MarketingCallsearch", "CUSTENQUIRY", "Customer", "", "", "", "", "", "", "", "", "");

                //    break;
                case "Part":
                    SW.SWComSearch("NPD_Callsearch", "PARTENQUIRY1", "Part", "", "", "", "", "", "", "", "", "");
                    break;
                case "ProcessCode":
                    SW.SWComSearch("NPD_Callsearch", "Process", "ProcessCode", TxtPartNo.Text, "", "", "", "", "", "", "", "");
                    break;
                //case "MachineCode":
                //    SW.SWComSearch("MarketingCallsearch", "Machine", "MachineCode", "", "", "", "", "", "", "", "", "");
                //    break;
                case "Filter1":
                    SW.SWComSearch("NPD_Callsearch", "Customer2", "Filter1", MdlAuto.StrAccYear, TxtSCustCode.Text, DTP4.Text, DTP5.Text, "", "", "", "", "");
                    break;
                case "Filter2":
                    SW.SWComSearch("NPD_Callsearch", "Enquiry3", "Filter2", MdlAuto.StrAccYear, TxtSEnquiryNo.Text, DTP4.Text, DTP5.Text, "", "", "", "", "");
                    break;
                case "CheckedBy":
                    SW.SWComSearch("NPD_Callsearch", "Checked", "CheckedBy", "", "", "", "", "", "", "", "", "");
                    break;
                case "ValidatedBy":
                    SW.SWComSearch("NPD_Callsearch", "Checked", "ValidatedBy", "", "", "", "", "", "", "", "", "");
                    break;
              

            }

        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "Filter1":
                        TxtSEnquiryNo.Text = FrmViewNew.listvar;
                        TxtSEnquiryNo.ForeColor = Color.Black;
                        break;
                    case "Filter2":
                        TxtSCustCode.Text = FrmViewNew.listvar;
                        TxtSCustCode.ForeColor = Color.Black;
                        break;
                    case "Location":
                        TxtLocationCode.Text = FrmViewNew.listvar;
                        TxtLocationName.Text = FrmViewNew.ListSubVar;
                        break;
                
                    case "Part":
                        TxtPartNo.Text = FrmViewNew.listvar;
                        TxtPartName.Text = FrmViewNew.ListSubVar;
                        TxtCustCode.Text = FrmViewNew.ListSubVar1;
                        TxtCustomerName.Text = FrmViewNew.ListSubVar2;
                        break;
                    case "ProcessCode":
                        TxtProcessCode.Text = FrmViewNew.listvar;
                        TxtProcessName.Text = FrmViewNew.ListSubVar;
                        break;
                    //case "MachineCode":
                    //    TxtMachineCode.Text = FrmViewNew.listvar;
                    //    TxtMachineName.Text = FrmViewNew.ListSubVar;
                    //    break;
                    case "CheckedBy":
                        TxtCheckedName.Text = FrmViewNew.ListSubVar;
                        break;
                    case "ValidatedBy":
                        TxtValidatedName.Text = FrmViewNew.ListSubVar;
                        break;
                    
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayHeaderTable(String EntryNo)
        {
            DataSet DS = new DataSet();
            DS = BL.SelectPV(EntryNo, "SelectHd");
            if (DS.Tables[0].Rows.Count > 0)
            {

                // TxtEntryNo.Text = DS.Tables[0].Rows[0]["EntryNo"].ToString();
                TxtLocationCode.Text = DS.Tables[0].Rows[0]["LocationCode"].ToString();
                TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                TxtAccYear.Text = DS.Tables[0].Rows[0]["AccYear"].ToString();
                TxtProcessCode.Text = DS.Tables[0].Rows[0]["ProcessCode"].ToString();
                TxtPartNo.Text = DS.Tables[0].Rows[0]["PartNo"].ToString();
                TxtPartName.Text = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DS.Tables[0].Rows[0]["PartNo"].ToString());
                if (Convert.ToString(DS.Tables[0].Rows[0]["PVRDate"]) != "")
                {
                    dateTimePicker3.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["PVRDate"]).ToString("dd/MM/yyyy");
                }
                else
                {
                    dateTimePicker3.Text = "";
                }

                TxtCustCode.Text = DS.Tables[0].Rows[0]["CustomerCode"].ToString();
                TxtProcessName.Text = DS.Tables[0].Rows[0]["ProcessName"].ToString();
                TxtMachineCode.Text = DS.Tables[0].Rows[0]["MachineCode"].ToString();
                TxtMachineName.Text = DS.Tables[0].Rows[0]["MachineName"].ToString();
                TxtProductRequire.Text = DS.Tables[0].Rows[0]["ProductsReq"].ToString();
                TxtToolNo.Text = DS.Tables[0].Rows[0]["ToolNo"].ToString();
                TxtConculation.Text = DS.Tables[0].Rows[0]["Calculation"].ToString();

                TxtValidatedName.Text = DS.Tables[0].Rows[0]["ValidatedBy"].ToString();
                TxtPreparedName.Text = DS.Tables[0].Rows[0]["PreparedBy"].ToString();
                TxtCheckedName.Text = DS.Tables[0].Rows[0]["CheckedBy"].ToString();
                TxtPVRemarks.Text = DS.Tables[0].Rows[0]["Remarks"].ToString();
                comboBox1.Text = DS.Tables[0].Rows[0]["TrailResults"].ToString();
            
            }
        }




        public void DisplayDtTable(String EntryNo)
        {
            try
            {
                // string str = Convert.ToString(GrdCustEntry.CurrentRow.Cells[0].Value);
                FGrdPVProcess.Rows.Count = 2;
                DataSet DS = new DataSet();
                DS = BL.SelectPV(EntryNo, "SelectDt");
              
                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    //FGrdPLCP.Rows.Add();
                    for (int i = 0; i < row; i++)
                    {
                        FGrdPVProcess.Rows.Add();
                        FGrdPVProcess[i + 2, 1] = DS.Tables[0].Rows[i]["Description"].ToString();
                        FGrdPVProcess[i + 2, 2] = DS.Tables[0].Rows[i]["ProcessDesc1"].ToString();
                        FGrdPVProcess[i + 2, 3] = DS.Tables[0].Rows[i]["ProcessDesc2"].ToString();
                        FGrdPVProcess[i + 2, 4] = DS.Tables[0].Rows[i]["ProcessDesc3"].ToString();
                        FGrdPVProcess[i + 2, 5] = DS.Tables[0].Rows[i]["ProcessDesc4"].ToString();
                        FGrdPVProcess[i + 2, 6] = DS.Tables[0].Rows[i]["ProcessDesc5"].ToString();
                        FGrdPVProcess[i + 2, 7] = DS.Tables[0].Rows[i]["ProcessDesc6"].ToString();
                        FGrdPVProcess[i + 2, 8] = DS.Tables[0].Rows[i]["Remarks"].ToString();


                    }
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
            SW.SWRowHeaderNocomp1(FGrdPVProcess);
        }

        public void DisplayDtTable1(String EntryNo)
        {
            try
            {
                FGrdPVTool.Rows.Count = 2;
                // string str = Convert.ToString(GrdCustEntry.CurrentRow.Cells[0].Value);
                DataSet DS = new DataSet();
                DS = BL.SelectPV(EntryNo, "SelectDt1");
                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    //FGrdCoreTeam.Rows.Add();
                    for (int i = 0; i < row; i++)
                    {
                        FGrdPVTool.Rows.Add();
                        FGrdPVTool[i + 2, 1] = DS.Tables[0].Rows[i]["Description"].ToString();
                        FGrdPVTool[i + 2, 2] = DS.Tables[0].Rows[i]["ToolDesc1"].ToString();
                        FGrdPVTool[i + 2, 3] = DS.Tables[0].Rows[i]["ToolDesc2"].ToString();
                        FGrdPVTool[i + 2, 4] = DS.Tables[0].Rows[i]["ToolDesc3"].ToString();
                        FGrdPVTool[i + 2, 5] = DS.Tables[0].Rows[i]["ToolDesc4"].ToString();
                        FGrdPVTool[i + 2, 6] = DS.Tables[0].Rows[i]["ToolDesc5"].ToString();
                        FGrdPVTool[i + 2, 7] = DS.Tables[0].Rows[i]["ToolDesc6"].ToString();
                        FGrdPVTool[i + 2, 8] = DS.Tables[0].Rows[i]["Remarks"].ToString();

                    }
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
            SW.SWRowHeaderNocomp1(FGrdPVTool);
        }

        public void DisplayDtTable2(String EntryNo)
        {
            try
            {
                FGrdPVGeneral.Rows.Count = 2;
                // string str = Convert.ToString(GrdCustEntry.CurrentRow.Cells[0].Value);
                DataSet DS = new DataSet();
                DS = BL.SelectPV(EntryNo, "SelectGeneralDt");
                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    //FGrdSpecification.Rows.Add();
                    for (int i = 0; i < row; i++)
                    {
                        FGrdPVGeneral.Rows.Add();
                        FGrdPVGeneral[i + 2, 1] = DS.Tables[0].Rows[i]["Description"].ToString();
                        FGrdPVGeneral[i + 2, 2] = DS.Tables[0].Rows[i]["GeneralDesc1"].ToString();
                        FGrdPVGeneral[i + 2, 3] = DS.Tables[0].Rows[i]["GeneralDesc2"].ToString();
                        FGrdPVGeneral[i + 2, 4] = DS.Tables[0].Rows[i]["GeneralDesc3"].ToString();
                        FGrdPVGeneral[i + 2, 5] = DS.Tables[0].Rows[i]["GeneralDesc4"].ToString();
                        FGrdPVGeneral[i + 2, 6] = DS.Tables[0].Rows[i]["GeneralDesc5"].ToString();
                        FGrdPVGeneral[i + 2, 7] = DS.Tables[0].Rows[i]["GeneralDesc6"].ToString();
                        FGrdPVGeneral[i + 2, 8] = DS.Tables[0].Rows[i]["Remarks"].ToString();

                    }
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
            SW.SWRowHeaderNocomp1(FGrdPVGeneral);
        }



        public void DisplayDtTable3(String EntryNo)
        {
            try
            {
                FlxGrdStudy.Rows.Count = 1;
                DataSet DS = new DataSet();
                DS = BL.SelectPV(EntryNo, "SelectStudy");
                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        FlxGrdStudy.Rows.Add();
                        FlxGrdStudy[i + 1, 1] = DS.Tables[0].Rows[i]["Description"].ToString();
                        FlxGrdStudy[i + 1, 2] = DS.Tables[0].Rows[i]["Target"].ToString();
                        FlxGrdStudy[i + 1, 3] = DS.Tables[0].Rows[i]["Basis"].ToString();
                        FlxGrdStudy[i + 1, 4] = DS.Tables[0].Rows[i]["Remaks"].ToString();
                    }
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
            SW.SWRowHeaderNocomp1(FGrdPVGeneral);
        }
        private void FrmPV_FormClosing(object sender, FormClosingEventArgs e)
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
            SW.SetFunctionalrights("Marketing", "Customer Schedule");
            e.Cancel = true;
            // SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");
        }

        private void FrmPV_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Marketing", "Customer Schedule");
            GrdFill();
            GrdFill1();
            GrdFill2();
            GrdDetails();
            GrdDetails1();
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            SW.SWDatePicker(this);
            SW.SWFormColor(this);
            SW.SWLabelColor(this);
            TxtPreparedName.Text = MdlAuto.StrUserName;


            SW.SWFormButtonStatus(this, "");


            TxtLocationCode.Focus();
            FillGrid("FillGrid");
            CmbPageSize.SelectedIndex = 0;
            FGrdPVProcess.Rows.Count = 1;
            FGrdPVProcess.Rows.Count = 2;
            FGrdPVTool.Rows.Count = 1;
            FGrdPVTool.Rows.Count = 2;
           
            FGrdPVGeneral.Rows.Count = 1;
            FGrdPVGeneral.Rows.Count = 2;
            //FlxGrdStudy.Rows[1].Cols[1].AllowEditing = false;
            CodeGen();

            //if (tabControl1.SelectedTab.Text == "Process Parameters")
            //{
                DataTable DtData = new DataTable();

                {

                    FGrdPVProcess.Rows.Count = 3;
                    FGrdPVProcess.Rows.Fixed = 2;
                    int k = 0;

                    k = DtData.Rows.Count * 1;
                    FGrdPVProcess.Cols.Count = k + 8;
                    //GrdProcessPart.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;


                    FGrdPVProcess.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.RestrictCols;
                    FGrdPVProcess[0, 0] = "SI.No";
                    FGrdPVProcess[1, 0] = "SI.No";
                    FGrdPVProcess.Cols[0].AllowMerging = true;
                    FGrdPVProcess.Cols[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;




                    FGrdPVProcess.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.RestrictCols;
                    FGrdPVProcess[0, 1] = "Process Parameters";
                    FGrdPVProcess[1, 1] = "Process Parameters";
                    FGrdPVProcess.Cols[1].AllowMerging = true;
                    FGrdPVProcess.Cols[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

                    for (int i = 2; i < k + 8; i++)
                    {
                        FGrdPVProcess[0, i] = "Trails";
                    }


                    FGrdPVProcess[1, 0] = "SI.No";
                    FGrdPVProcess[1, 1] = "Process Parameters";
                    FGrdPVProcess[1, 2] = "1";
                    FGrdPVProcess[1, 3] = "2";
                    FGrdPVProcess[1, 4] = "3";
                    FGrdPVProcess[1, 5] = "4";
                    FGrdPVProcess[1, 6] = "5";
                    FGrdPVProcess[1, 7] = "6";



                    FGrdPVProcess.Cols.Add();
                    FGrdPVProcess.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.RestrictCols;
                    FGrdPVProcess[0, FGrdPVProcess.Cols.Count - 1] = "Remarks";
                    FGrdPVProcess[1, FGrdPVProcess.Cols.Count - 1] = "Remarks";
                    FGrdPVProcess.Cols[FGrdPVProcess.Cols.Count - 1].AllowMerging = true;
                    FGrdPVProcess.Cols[FGrdPVProcess.Cols.Count - 1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

                    for (int i = 0; i <= 2; i++)
                    {
                        FGrdPVProcess.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.RestrictCols;
                        FGrdPVProcess.Rows[i].AllowMerging = true;
                    }
                    FGrdPVProcess.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    FGrdPVProcess.Cols[FGrdPVProcess.Cols.Count - 1].AllowMerging = true;

                    //FGrdPVTool.Cols[8].AllowEditing = false;


                    FGrdPVProcess.Cols[0].Width = 70;
                    FGrdPVProcess.Cols[1].Width = 250;
                    FGrdPVProcess.Cols[2].Width = 100;
                    FGrdPVProcess.Cols[3].Width = 100;
                    FGrdPVProcess.Cols[4].Width = 100;
                    FGrdPVProcess.Cols[5].Width = 100;
                    FGrdPVProcess.Cols[6].Width = 100;
                    FGrdPVProcess.Cols[7].Width = 100;
                    FGrdPVProcess.Cols[8].Width = 300;

                }
            //}
            //if (tabControl1.SelectedTab.Text == "Tool Parameters")
            //{
                DataTable DtData1 = new DataTable();

                {
                    //GrdFill1();
                    FGrdPVTool.Rows.Count = 3;
                    FGrdPVTool.Rows.Fixed = 2;
                    int k = 0;

                    k = DtData.Rows.Count * 1;
                    FGrdPVTool.Cols.Count = k + 8;
                    //GrdProcessPart.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;


                    FGrdPVTool.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.RestrictCols;
                    FGrdPVTool[0, 0] = "SI.No";
                    FGrdPVTool[1, 0] = "SI.No";
                    FGrdPVTool.Cols[0].AllowMerging = true;
                    FGrdPVTool.Cols[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;




                    FGrdPVTool.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.RestrictCols;
                    FGrdPVTool[0, 1] = "Tool Parameters";
                    FGrdPVTool[1, 1] = "Tool Parameters";
                    FGrdPVTool.Cols[1].AllowMerging = true;
                    FGrdPVTool.Cols[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

                    for (int i = 2; i < k + 8; i++)
                    {
                        FGrdPVTool[0, i] = "Trails";
                    }


                    FGrdPVTool[1, 0] = "SI.No";
                    FGrdPVTool[1, 1] = "Tool Parameters";
                    FGrdPVTool[1, 2] = "1";
                    FGrdPVTool[1, 3] = "2";
                    FGrdPVTool[1, 4] = "3";
                    FGrdPVTool[1, 5] = "4";
                    FGrdPVTool[1, 6] = "5";
                    FGrdPVTool[1, 7] = "6";



                    FGrdPVTool.Cols.Add();
                    FGrdPVTool.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.RestrictCols;
                    FGrdPVTool[0, FGrdPVTool.Cols.Count - 1] = "Remarks";
                    FGrdPVTool[1, FGrdPVTool.Cols.Count - 1] = "Remarks";
                    FGrdPVTool.Cols[FGrdPVTool.Cols.Count - 1].AllowMerging = true;
                    FGrdPVTool.Cols[FGrdPVTool.Cols.Count - 1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

                    for (int i = 0; i <= 2; i++)
                    {
                        FGrdPVTool.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.RestrictCols;
                        FGrdPVTool.Rows[i].AllowMerging = true;
                    }
                    FGrdPVTool.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    FGrdPVTool.Cols[FGrdPVTool.Cols.Count - 1].AllowMerging = true;

                    //FGrdPVTool.Cols[8].AllowEditing = false;


                    FGrdPVTool.Cols[0].Width = 70;
                    FGrdPVTool.Cols[1].Width = 250;
                    FGrdPVTool.Cols[2].Width = 100;
                    FGrdPVTool.Cols[3].Width = 100;
                    FGrdPVTool.Cols[4].Width = 100;
                    FGrdPVTool.Cols[5].Width = 100;
                    FGrdPVTool.Cols[6].Width = 100;
                    FGrdPVTool.Cols[7].Width = 100;
                    FGrdPVTool.Cols[8].Width = 300;
                }
            //}

                DataTable DtData2 = new DataTable();

                {
                    FGrdPVGeneral.Rows.Count = 3;
                    FGrdPVGeneral.Rows.Fixed = 2;
                    int B = 0;

                    B = DtData.Rows.Count * 1;
                    FGrdPVGeneral.Cols.Count = B + 8;
                    //GrdProcessPart.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;


                    FGrdPVGeneral.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.RestrictCols;
                    FGrdPVGeneral[0, 0] = "SI.No";
                    FGrdPVGeneral[1, 0] = "SI.No";
                    FGrdPVGeneral.Cols[0].AllowMerging = true;
                    FGrdPVGeneral.Cols[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;




                    FGrdPVGeneral.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.RestrictCols;
                    FGrdPVGeneral[0, 1] = "General";
                    FGrdPVGeneral[1, 1] = "General";
                    FGrdPVGeneral.Cols[1].AllowMerging = true;
                    FGrdPVGeneral.Cols[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

                    for (int i = 2; i < B + 8; i++)
                    {
                        FGrdPVGeneral[0, i] = "Trails";
                    }


                    FGrdPVGeneral[1, 0] = "SI.No";
                    FGrdPVGeneral[1, 1] = "General";
                    FGrdPVGeneral[1, 2] = "1";
                    FGrdPVGeneral[1, 3] = "2";
                    FGrdPVGeneral[1, 4] = "3";
                    FGrdPVGeneral[1, 5] = "4";
                    FGrdPVGeneral[1, 6] = "5";
                    FGrdPVGeneral[1, 7] = "6";


                    FGrdPVGeneral.Cols.Add();
                    FGrdPVGeneral.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.RestrictCols;
                    FGrdPVGeneral[0, FGrdPVGeneral.Cols.Count - 1] = "Remarks";
                    FGrdPVGeneral[1, FGrdPVGeneral.Cols.Count - 1] = "Remarks";
                    FGrdPVGeneral.Cols[FGrdPVGeneral.Cols.Count - 1].AllowMerging = true;
                    FGrdPVGeneral.Cols[FGrdPVGeneral.Cols.Count - 1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

                    for (int i = 0; i <= 2; i++)
                    {
                        FGrdPVGeneral.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.RestrictCols;
                        FGrdPVGeneral.Rows[i].AllowMerging = true;
                    }
                    FGrdPVGeneral.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    FGrdPVGeneral.Cols[FGrdPVGeneral.Cols.Count - 1].AllowMerging = true;

                    //FGrdPVGeneral.Cols[8].AllowEditing = false;

                    FGrdPVGeneral.Cols[0].Width = 70;
                    FGrdPVGeneral.Cols[1].Width = 250;
                    FGrdPVGeneral.Cols[2].Width = 150;
                    FGrdPVGeneral.Cols[3].Width = 150;
                    FGrdPVGeneral.Cols[4].Width = 150;
                    FGrdPVGeneral.Cols[5].Width = 150;
                    FGrdPVGeneral.Cols[6].Width = 150;
                    FGrdPVGeneral.Cols[7].Width = 150;
                    FGrdPVGeneral.Cols[8].Width = 150;

                    FGrdPVGeneral.Rows.Add(4);
                    (FGrdPVGeneral[2, 1]) = " Operator";
                    (FGrdPVGeneral[3, 1]) = "Cycle Time  in Sec ( 30 ~ 50 Sec )";
                    (FGrdPVGeneral[4, 1]) = "QTY Produced In Nos:";
                    (FGrdPVGeneral[5, 1]) = " Achieved Productivity:";
                    (FGrdPVGeneral[6, 1]) = "Accpeted Qty in Nos";



                    (FGrdPVGeneral[2, 2]) = "Bapi";
                    (FGrdPVGeneral[3, 2]) = "18";
                    (FGrdPVGeneral[4, 2]) = "200";
                    (FGrdPVGeneral[5, 2]) = "67";
                    (FGrdPVGeneral[6, 2]) = "200";

                    (FGrdPVGeneral[2, 3]) = "Bapi";
                    (FGrdPVGeneral[3, 3]) = "16";
                    (FGrdPVGeneral[4, 3]) = "225";
                    (FGrdPVGeneral[5, 3]) = "75";
                    (FGrdPVGeneral[6, 3]) = "225";

                    (FGrdPVGeneral[2, 4]) = "Bapi";
                    (FGrdPVGeneral[3, 4]) = "18";
                    (FGrdPVGeneral[4, 4]) = "200";
                    (FGrdPVGeneral[5, 4]) = "67";
                    (FGrdPVGeneral[6, 4]) = "200";

                    (FGrdPVGeneral[2, 5]) = "Bapi";
                    (FGrdPVGeneral[3, 5]) = "14";
                    (FGrdPVGeneral[4, 5]) = "250";
                    (FGrdPVGeneral[5, 5]) = "83";
                    (FGrdPVGeneral[6, 5]) = "250";

                    (FGrdPVGeneral[2, 6]) = "Bapi";
                    (FGrdPVGeneral[3, 6]) = "14";
                    (FGrdPVGeneral[4, 6]) = "250";
                    (FGrdPVGeneral[5, 6]) = "83";
                    (FGrdPVGeneral[6, 6]) = "250";

                    (FGrdPVGeneral[2, 7]) = "Bapi";
                    (FGrdPVGeneral[3, 7]) = "14";
                    (FGrdPVGeneral[4, 7]) = "250";
                    (FGrdPVGeneral[5, 7]) = "83";
                    (FGrdPVGeneral[6, 7]) = "250";

                }
            SW.SWRowHeaderNocomp(FlxGrdStudy);
            SW.SWRowHeaderNocomp1(FGrdPVProcess);
            SW.SWRowHeaderNocomp1(FGrdPVTool);
            SW.SWRowHeaderNocomp1(FGrdPVGeneral);
            }
      

        private void FlexEditPLCP_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                if (FlexEditPLCP.MouseRow > 0)
                {
                    int CurrentRow = FlexEditPLCP.Row;
                    if (CurrentRow >= 1)
                    {
                        if (Convert.ToString(FlexEditPLCP[CurrentRow, 1]) != "" || Convert.ToString(FlexEditPLCP[CurrentRow, 1]) != null)
                        {
                            if (FlexEditPLCP.ColSel == 5)
                            {
                                SW.SetFunctionalrights("Marketing", "Customer Schedule");
                                //  MonthlySchedule_Activated("", e);
                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                string sp = Convert.ToString(FlexEditPLCP[CurrentRow, 1]);
                                string[] sps;
                                sps = sp.Split("/".ToCharArray());
                                TxtPlanNo.Text = Convert.ToString(FlexEditPLCP[CurrentRow, 1]).Substring(sps[0].Length - 5, 5);
                                //TxtSchAcc.Text = sps[1];
                                DisplayHeaderTable(sp);
                                DisplayDtTable(sp);
                                DisplayDtTable1(sp);
                                DisplayDtTable2(sp);
                                DisplayDtTable3(sp);
                                tabControl1.SelectedTab = Add;
                                SW.SWFormButtonStatus(this, "Update");
                                FGrdPVTool.Col = 1;
                                FGrdPVProcess.Col = 1;
                                FGrdPVGeneral.Col = 1;
                                TxtPreparedName.Text = MdlAuto.StrUserName;
                            }
                            else if (FlexEditPLCP.ColSel == 6)
                            {

                                StrAction = "Delete";
                                FlexEditPLCP.Col = 1;
                                string SchNo = Convert.ToString(FlexEditPLCP[CurrentRow, 1]);
                                //string TblSchNo = SW.SWGet_Name("MonthSchNo", "Tbl_SchMonthHd", "MonthSchNo", SchNo);
                                //if (SchNo == TblSchNo)
                                //{
                                //if (SW.ChkReverseData("This Schedule No", "Tbl_SchAmdHd", "MonthSchNo", Convert.ToString(FlexEditPLCP[CurrentRow, 1]), "", "", "Schedule Amendment"))
                                //{
                                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        //String StrDeleteErrorResult;
                                        DataTable DeleteDtData = new DataTable();
                                        DeleteDtData = BL.DeletePV(Convert.ToString(FlexEditPLCP[CurrentRow, 1]), "Delete");

                                        //StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                        ////if (StrDeleteErrorResult == "547")
                                        ////{
                                        ////    MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                        ////}
                                        //else if (StrDeleteErrorResult == "No Error")
                                        //{
                                            MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                            TxtSEnquiryNo.Clear();
                                            FillGrid("FillGrid");
                                            DtData.Rows.Clear();
                                            DtData1.Rows.Clear();
                                            FlexEditPLCP.Rows.Count = 1;
                                            FGrdPVProcess.Rows.Count = 1;
                                            FGrdPVTool.Rows.Count = 1;
                                            FGrdPVGeneral.Rows.Count = 1;
                                            SW.SWCntrlsClear(this);
                                            StrAction = "Save";
                                            SW.SWFormButtonStatus(this, "Save");
                                            FGrdPVProcess.Rows.Count = 2;
                                            int Row = FGrdPVProcess.Row;
                                              //SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
                                            DTP4.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                                            TxtPreparedName.Text = MdlAuto.StrUserName;


                                        }
                                        //else
                                        //{
                                        //    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                        //}
                                    //}

                                    //}
                                }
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

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PV");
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
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PV");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Customer");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PV");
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PV");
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

        private void TxtCustCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Customer");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PV");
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PV");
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

        private void TxtSEnquiryNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Filter1");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PV");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSCustCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Filter2");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PV");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEnquiryNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Filter1");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PV");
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

        private void TxtSCustCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Filter2");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PV");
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
                if (TxtProcessCode.Text == "")
                {
                    MessageBox.Show("ProcessCode Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtLocationCode.Focus();
                    return;
                }
                if (TxtMachineCode.Text == "")
                {
                    MessageBox.Show("MachineCode Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtLocationCode.Focus();
                    return;
                }
                if (TxtPartNo.Text == "")
                {
                    MessageBox.Show("PartNo Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtLocationCode.Focus();
                    return;
                }
                else
                {
                    //if (SW.ValidateForm(this))
                    //{
                    if (SW.SWFlxGridValidate(FGrdPVProcess))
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
                    FGrdPVProcess.Rows.Count = 1;
                    FGrdPVProcess.Rows.Count = 2;
                    FGrdPVTool.Rows.Count = 1;
                    FGrdPVTool.Rows.Count = 2;
                    FGrdPVGeneral.Rows.Count = 1;
                    FGrdPVGeneral.Rows.Count = 2;
                    FlxGrdStudy.Rows.Count = 1;
                    FlxGrdStudy.Rows.Count = 2;
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    FillGrid("FillGrid");
                    CodeGen();
                    GrdDetails();

                    //AutoGen();
                    TxtLocationCode.Focus();
                    SW.SWRowHeaderNocomp(FlxGrdStudy);
                    SW.SWRowHeaderNocomp1(FGrdPVProcess);
                    SW.SWRowHeaderNocomp1(FGrdPVTool);
                    SW.SWRowHeaderNocomp1(FGrdPVGeneral);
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

        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (tabControl1.SelectedTab.Text == "Edit")
                {
                    SW.SWCntrlsClear(this);
                    //FlxGrdMeasureSysAnalysis.Rows.Count = 1;

                    CodeGen();
                    StrAction = "Save";
                    FillGrid("FillGrid");

                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    TxtPreparedName.Text = MdlAuto.StrUserName;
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
                        TxtPreparedName.Text = MdlAuto.StrUserName;
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
            SW.SWRowHeaderNoComp(FlexEditPLCP);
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
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PV");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustCode_KeyDown(object sender, KeyEventArgs e)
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
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PV");
                        FrmV.Show(this);
                    }
                }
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
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PV");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEnquiryNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    TxtLocationCode.ReadOnly = true;
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Filter1");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PV");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSCustCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    TxtLocationCode.ReadOnly = true;
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Filter2");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PV");
                        FrmV.Show(this);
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
            FillGrid("FillGrid");
            TxtSEnquiryNo.Clear();
            TxtSCustCode.Clear();
            SW.SWRowHeaderNoComp(FlexEditPLCP);
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            SFill();
        }

        private void FGrdPVProcess_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (FGrdPVProcess.Rows.Count > 1)
                {
                    SW.C1RowDelete(FGrdPVProcess);
                    SW.SWRowHeaderNocomp(FGrdPVProcess);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(FGrdPVProcess);
                SW.SWRowHeaderNocomp(FGrdPVProcess);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FGrdPVProcess, FGrdPVProcess.Cols.Count, 13);
                SW.SWRowHeaderNocomp(FGrdPVProcess);
            }
        }

        private void FGrdPVTool_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (FGrdPVTool.Rows.Count > 1)
                {
                    SW.C1RowDelete(FGrdPVTool);
                    SW.SWRowHeaderNocomp(FGrdPVTool);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(FGrdPVTool);
                SW.SWRowHeaderNocomp(FGrdPVTool);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FGrdPVTool, FGrdPVTool.Cols.Count, 13);
                SW.SWRowHeaderNocomp(FGrdPVTool);
            }
        }

        private void FGrdPVGeneral_KeyDown(object sender, KeyEventArgs e)
        {
           
        }

        private void TxtProcessCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("ProcessCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PV");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtProcessCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("ProcessCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PV");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtProcessCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("ProcessCode");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PV");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtMachineCode_DoubleClick(object sender, EventArgs e)
        {
            //try
            //{
            //    if (BtnSubmit.Text == "&Submit")
            //    {
            //        Callsearch("MachineCode");
            //        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PV");
            //        FrmV.Show(this);

            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtMachineCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            //    {
            //        Callsearch("MachineCode");
            //        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PV");
            //        FrmV.ShowDialog(this);
            //        e.Handled = true;
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtMachineCode_KeyDown(object sender, KeyEventArgs e)
        {

            //int keyCode = (int)Keys.F1;
            //if ((int)e.KeyCode == keyCode)
            //{
            //    Callsearch("MachineCode");
            //    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PV");
            //    FrmV.ShowDialog(this);
            //}
            //else
            //{
            //    e.SuppressKeyPress = false;
            //}
        }

        private void FGrdPVProcess_Click(object sender, EventArgs e)
        {

        }

        private void GrdFill()
        {
            FGrdPVProcess.Clear();
            FGrdPVProcess.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.Free;
            FGrdPVProcess.Rows[1].AllowMerging = true;
            FGrdPVProcess.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FGrdPVProcess.Rows[2].AllowMerging = true;
            FGrdPVProcess.Rows[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

            FGrdPVProcess.Cols[0].AllowMerging = true;
            FGrdPVProcess.Cols[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FGrdPVProcess.Cols[1].AllowMerging = true;
            FGrdPVProcess.Cols[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FGrdPVProcess.Cols[2].AllowMerging = true;
            FGrdPVProcess.Cols[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FGrdPVProcess.Rows[0].AllowMerging = true;
            FGrdPVProcess.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //FGrdPVProcess.Cols[3].AllowMerging = true;

            FGrdPVProcess.Cols[3].AllowMerging = true;
            FGrdPVProcess.Cols[3].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FGrdPVProcess.Cols[4].AllowMerging = true;
            FGrdPVProcess.Cols[4].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FGrdPVProcess.Cols[5].AllowMerging = true;
            FGrdPVProcess.Cols[5].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FGrdPVProcess.Cols[6].AllowMerging = true;
            FGrdPVProcess.Cols[6].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FGrdPVProcess.Cols[7].AllowMerging = true;
            FGrdPVProcess.Cols[7].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FGrdPVProcess.Cols[8].AllowMerging = true;
            FGrdPVProcess.Cols[8].StyleNew.TextAlign = TextAlignEnum.CenterCenter;



            FGrdPVProcess[0, 0] = "SINo";
            FGrdPVProcess[1, 0] = "SINo";
            FGrdPVProcess[0, 1] = "Process Parameters";
            FGrdPVProcess[1, 1] = "Process Parameters";
            FGrdPVProcess[0, 2] = "Trails1";
            FGrdPVProcess[0, 3] = "Trails2";
            FGrdPVProcess[0, 4] = "Trails3";
            FGrdPVProcess[0, 5] = "Trails4";
            FGrdPVProcess[0, 6] = "Trails5";
            FGrdPVProcess[0, 7] = "Trails6";

            FGrdPVProcess[1, 2] = "1";
            FGrdPVProcess[1, 3] = "2";
            FGrdPVProcess[1, 4] = "3";
            FGrdPVProcess[1, 5] = "4";
            FGrdPVProcess[1, 6] = "5";
            FGrdPVProcess[1, 7] = "6";

            FGrdPVProcess[0, 8] = "Remarks";
            FGrdPVProcess[1, 8] = "Remarks";


            SW.SWRowHeaderNocomp1(FGrdPVProcess);
        }


        private void GrdFill1()
        {
            FGrdPVTool.Clear();
            FGrdPVTool.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.Free;
            FGrdPVTool.Rows[1].AllowMerging = true;
            FGrdPVTool.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FGrdPVTool.Rows[2].AllowMerging = true;
            FGrdPVTool.Rows[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

            FGrdPVTool.Cols[0].AllowMerging = true;
            FGrdPVTool.Cols[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FGrdPVTool.Cols[1].AllowMerging = true;
            FGrdPVTool.Cols[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FGrdPVTool.Cols[2].AllowMerging = true;
            FGrdPVTool.Cols[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FGrdPVTool.Rows[0].AllowMerging = true;
            FGrdPVTool.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //FGrdPVProcess.Cols[3].AllowMerging = true;

            FGrdPVTool.Cols[3].AllowMerging = true;
            FGrdPVTool.Cols[3].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FGrdPVTool.Cols[4].AllowMerging = true;
            FGrdPVTool.Cols[4].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FGrdPVTool.Cols[5].AllowMerging = true;
            FGrdPVTool.Cols[5].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FGrdPVTool.Cols[6].AllowMerging = true;
            FGrdPVTool.Cols[6].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FGrdPVTool.Cols[7].AllowMerging = true;
            FGrdPVTool.Cols[7].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FGrdPVTool.Cols[8].AllowMerging = true;
            FGrdPVTool.Cols[8].StyleNew.TextAlign = TextAlignEnum.CenterCenter;



            FGrdPVTool[0, 0] = "SINo";
            FGrdPVTool[1, 0] = "SINo";
            FGrdPVTool[0, 1] = "Tool Parameters";
            FGrdPVTool[1, 1] = "Tool Parameters";
            FGrdPVTool[0, 2] = "Trails1";
            FGrdPVTool[0, 3] = "Trails2";
            FGrdPVTool[0, 4] = "Trails3";
            FGrdPVTool[0, 5] = "Trails4";
            FGrdPVTool[0, 6] = "Trails5";
            FGrdPVTool[0, 7] = "Trails6";

            FGrdPVTool[1, 2] = "1";
            FGrdPVTool[1, 3] = "2";
            FGrdPVTool[1, 4] = "3";
            FGrdPVTool[1, 5] = "4";
            FGrdPVTool[1, 6] = "5";
            FGrdPVTool[1, 7] = "6";

            FGrdPVTool[0, 8] = "Remarks";
            FGrdPVTool[1, 8] = "Remarks";

            
            SW.SWRowHeaderNocomp1(FGrdPVTool);
        }


        private void GrdFill2()
        {
            FGrdPVGeneral.Clear();
            FGrdPVGeneral.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.Free;
            FGrdPVGeneral.Rows[1].AllowMerging = true;
            FGrdPVGeneral.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FGrdPVGeneral.Rows[2].AllowMerging = true;
            FGrdPVGeneral.Rows[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

            FGrdPVGeneral.Cols[0].AllowMerging = true;
            FGrdPVGeneral.Cols[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FGrdPVGeneral.Cols[1].AllowMerging = true;
            FGrdPVGeneral.Cols[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FGrdPVGeneral.Cols[2].AllowMerging = true;
            FGrdPVGeneral.Cols[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FGrdPVGeneral.Rows[0].AllowMerging = true;
            FGrdPVGeneral.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //FGrdPVProcess.Cols[3].AllowMerging = true;

            FGrdPVGeneral.Cols[3].AllowMerging = true;
            FGrdPVGeneral.Cols[3].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FGrdPVGeneral.Cols[4].AllowMerging = true;
            FGrdPVGeneral.Cols[4].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FGrdPVGeneral.Cols[5].AllowMerging = true;
            FGrdPVGeneral.Cols[5].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FGrdPVGeneral.Cols[6].AllowMerging = true;
            FGrdPVGeneral.Cols[6].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FGrdPVGeneral.Cols[7].AllowMerging = true;
            FGrdPVGeneral.Cols[7].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FGrdPVGeneral.Cols[8].AllowMerging = true;
            FGrdPVGeneral.Cols[8].StyleNew.TextAlign = TextAlignEnum.CenterCenter;



            FGrdPVGeneral[0, 0] = "SINo";
            FGrdPVGeneral[1, 0] = "SINo";
            FGrdPVGeneral[0, 1] = "General";
            FGrdPVGeneral[1, 1] = "General";
            FGrdPVGeneral[0, 2] = "Trails1";
            FGrdPVGeneral[0, 3] = "Trails2";
            FGrdPVGeneral[0, 4] = "Trails3";
            FGrdPVGeneral[0, 5] = "Trails4";
            FGrdPVGeneral[0, 6] = "Trails5";
            FGrdPVGeneral[0, 7] = "Trails6";

            FGrdPVGeneral[1, 2] = "1";
            FGrdPVGeneral[1, 3] = "2";
            FGrdPVGeneral[1, 4] = "3";
            FGrdPVGeneral[1, 5] = "4";
            FGrdPVGeneral[1, 6] = "5";
            FGrdPVGeneral[1, 7] = "6";

            FGrdPVGeneral[0, 8] = "Remarks";
            FGrdPVGeneral[1, 8] = "Remarks";

            FGrdPVGeneral.Cols[0].Width = 70;
            FGrdPVGeneral.Cols[1].Width = 250;
            FGrdPVGeneral.Cols[2].Width = 250;
            FGrdPVGeneral.Cols[3].Width = 300;
            FGrdPVGeneral.Cols[4].Width = 300;
            FGrdPVGeneral.Cols[5].Width = 300;
            FGrdPVGeneral.Cols[6].Width = 300;


            GrdDetails1();
            SW.SWRowHeaderNocomp1(FGrdPVGeneral);
        }


        private void GrdDetails()
        {
            int selectedRow = FlxGrdStudy.Row; 
            FlxGrdStudy.Rows.Add(2);
            (FlxGrdStudy[1, 1]) = "Productivity / Shift";
            (FlxGrdStudy[2, 1]) = "Rejection in % or PPM";
            (FlxGrdStudy[3, 1]) = "Cycle time / Hrs";

            //FlxGrdStudy.Cols[1].AllowEditing = false;

           
            
        }
        
        private void GrdDetails1()
        {
            //FGrdPVGeneral.Rows.Add(6);
            //(FGrdPVGeneral[2, 1]) = " Operator";
            //(FGrdPVGeneral[3, 1]) = "Cycle Time  in Sec ( 30 ~ 50 Sec )";
            //(FGrdPVGeneral[4, 1]) = "QTY Produced In Nos:";
            //(FGrdPVGeneral[5, 1]) = " Achieved Productivity:";
            //(FGrdPVGeneral[6, 1]) = "Accpeted Qty in Nos";
           
            

            //(FGrdPVGeneral[2, 2]) = "Bapi";
            //(FGrdPVGeneral[3, 2]) = "18";
            //(FGrdPVGeneral[4, 2]) = "200";
            //(FGrdPVGeneral[5, 2]) = "67";
            //(FGrdPVGeneral[6, 2]) = "200";

            //(FGrdPVGeneral[2, 3]) = "Bapi";
            //(FGrdPVGeneral[3, 3]) = "16";
            //(FGrdPVGeneral[4, 3]) = "225";
            //(FGrdPVGeneral[5, 3]) = "75";
            //(FGrdPVGeneral[6, 3]) = "225";

            //(FGrdPVGeneral[2, 4]) = "Bapi";
            //(FGrdPVGeneral[3, 4]) = "18";
            //(FGrdPVGeneral[4, 4]) = "200";
            //(FGrdPVGeneral[5, 4]) = "67";
            //(FGrdPVGeneral[6, 4]) = "200";

            //(FGrdPVGeneral[2, 5]) = "Bapi";
            //(FGrdPVGeneral[3, 5]) = "14";
            //(FGrdPVGeneral[4, 5]) = "250";
            //(FGrdPVGeneral[5, 5]) = "83";
            //(FGrdPVGeneral[6, 5]) = "250";

            //(FGrdPVGeneral[2, 6]) = "Bapi";
            //(FGrdPVGeneral[3, 6]) = "14";
            //(FGrdPVGeneral[4, 6]) = "250";
            //(FGrdPVGeneral[5, 6]) = "83";
            //(FGrdPVGeneral[6, 6]) = "250";

            //(FGrdPVGeneral[2, 7]) = "Bapi";
            //(FGrdPVGeneral[3, 7]) = "14";
            //(FGrdPVGeneral[4, 7]) = "250";
            //(FGrdPVGeneral[5, 7]) = "83";
            //(FGrdPVGeneral[6, 7]) = "250";


            


           
            
           
        }
        private void comboBox1_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtValidatedName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ValidatedBy");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PV");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtValidatedName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    TxtLocationCode.ReadOnly = true;
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("ValidatedBy");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PV");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtValidatedName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ValidatedBy");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PV");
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

        private void TxtCheckedName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("CheckedBy");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PV");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCheckedName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    TxtLocationCode.ReadOnly = true;
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("CheckedBy");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PV");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCheckedName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("CheckedBy");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PV");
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

        private void FlxGrdStudy_KeyDown(object sender, KeyEventArgs e)
        {
            int SelectedRow = FlxGrdStudy.Row;
            int CurrentCol = FlxGrdStudy.Col;
            if (e.KeyCode == Keys.F2)
            {
                if (FlxGrdStudy.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlxGrdStudy);
                    SW.SWRowHeaderNocomp(FlxGrdStudy);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(FlxGrdStudy);
                SW.SWRowHeaderNocomp(FlxGrdStudy);
                if (Convert.ToString(FlxGrdStudy[SelectedRow, 1]) != "")
                {
                    for (int i = 0; i <= 3; i++)
                    {
                        FlxGrdStudy.Cols[1].AllowEditing = false;
                    }

                    for (int i = 4; i <= FlxGrdStudy.Rows.Count - 1; i++)
                    {
                        FlxGrdStudy.Cols[1].AllowEditing = true;
                    }
                }
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlxGrdStudy, FlxGrdStudy.Cols.Count, 13);
                SW.SWRowHeaderNocomp(FlxGrdStudy);
                if (Convert.ToString(FlxGrdStudy[SelectedRow, 1]) == "")
                {
                    FlxGrdStudy.Cols[1].AllowEditing = true;
                }
            }
        }

        private void FGrdPVProcess_KeyDown_1(object sender, KeyEventArgs e)
        {
        }

        private void FGrdPVTool_KeyDown_1(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (FGrdPVTool.Rows.Count > 1)
                {
                    SW.C1RowDelete(FGrdPVTool);
                    SW.SWRowHeaderNocomp1(FGrdPVTool);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(FGrdPVTool);
                SW.SWRowHeaderNocomp1(FGrdPVTool);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FGrdPVTool, FGrdPVTool.Cols.Count, 13);
                SW.SWRowHeaderNocomp1(FGrdPVTool);
            }
        }

        private void FGrdPVGeneral_KeyDown_1(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (FGrdPVGeneral.Rows.Count > 1)
                {
                    SW.C1RowDelete(FGrdPVGeneral);
                    SW.SWRowHeaderNocomp1(FGrdPVGeneral);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(FGrdPVGeneral);
                SW.SWRowHeaderNocomp1(FGrdPVGeneral);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FGrdPVGeneral, FGrdPVGeneral.Cols.Count, 13);
                SW.SWRowHeaderNocomp1(FGrdPVGeneral);
            }
        }

        private void FGrdPVProcess_KeyDown_2(object sender, KeyEventArgs e)
        {

            if (e.KeyCode == Keys.F2)
            {
                if (FGrdPVProcess.Rows.Count > 1)
                {
                    SW.C1RowDelete(FGrdPVProcess);
                    SW.SWRowHeaderNocomp1(FGrdPVProcess);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(FGrdPVProcess);
                SW.SWRowHeaderNocomp1(FGrdPVProcess);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FGrdPVProcess, FGrdPVProcess.Cols.Count, 13);
                SW.SWRowHeaderNocomp1(FGrdPVProcess);
            }
        }

        private void FlxGrdStudy_ImeModeChanged(object sender, EventArgs e)
        {

        }

        private void FlxGrdStudy_Click(object sender, EventArgs e)
        {
            int SelectedRow = FlxGrdStudy.Row;
            if (Convert.ToString(FlxGrdStudy[1, 1]) != "")
            {
                FlxGrdStudy.Cols[1].AllowEditing = false;
            }
            if (Convert.ToString(FlxGrdStudy[2, 1]) != "")
            {
                FlxGrdStudy.Cols[1].AllowEditing = false;
            }
            if (Convert.ToString(FlxGrdStudy[3, 1]) != "")
            {
                FlxGrdStudy.Cols[1].AllowEditing = false;
            }
            for (int i = 4; i <= FlxGrdStudy.Rows.Count - 1; i++)
            {
                if (Convert.ToString(FlxGrdStudy[i, 1]) == "" || Convert.ToString(FlxGrdStudy[i, 1]) != "")
                {
                    FlxGrdStudy.Cols[1].AllowEditing = true;
                }
            }
                
            }
        }
}
    //    else
    //{
    //}

   

        
     
        
    

