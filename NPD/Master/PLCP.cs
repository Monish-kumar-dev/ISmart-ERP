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
    public partial class FrmPLCP : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        DbLayer db = new DbLayer();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        DataTable DtData2 = new DataTable();
        DataTable DtAllocate2 = new DataTable();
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
        DataRow DRow2;

        SqlDataAdapter sda;
        SqlDataReader dr;

        public FrmPLCP(string EntryNo = "")
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            TxtPreparedName.Text = MdlAuto.StrUserName;
            
            label35.Visible = false;
            CmbStatus.Visible = false;
            if (!String.IsNullOrEmpty(EntryNo))
            {
                string sp = (Convert.ToString(EntryNo));
                string[] sps;
                sps = sp.Split("/".ToCharArray());
                int Count = sps.Length;

                //String AppLocCode = SW.SWGet_Name("LocationCode", "Tbl_NPDPCPLHd", "PCPLNo", sp);
               
                TxtPlanNo.Text = Convert.ToString(EntryNo).Substring(sps[0].Length - 5, 5);
                TxtAccYeary.Text = sps[1];
                //TxtAccYear.Text = "2018-2019";
                // TxtAmndNo.Text = sps[0].ToString().Substring(Convert.ToUInt16(AppLocCode.ToString().Length))+"/"+TxtAccYear.Text;
                DisplayHeaderTable(EntryNo);
                DisplayDtTable(EntryNo);
                DisplayDtTable1(EntryNo);
                //FGrdSpecification.Rows.Count = 2;
                DisplayDtTable2(EntryNo);
               
                BtnSubmit.Text = "&Update";
                StrAction = "Update";
                label17.Visible = true;
                label35.Visible = true;
                //lblAppHelp.Visible = true;
                CmbStatus.Visible = true;
                CmbStatus.Text = "No";
                //TxtApprovedBy.Visible = true;
                //string EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                //string EmployeeName = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", EmployeeCode);
                //TxtApprovedBy.Text = EmployeeName;

                if (BtnSubmit.Text == "&Update")
                {
                    if (CmbStatus.Text == "Yes")
                    {
                        CmbStatus.BackColor = Color.Green;
                        CmbStatus.SelectedItem = false;
                    }
                    
                    else if (CmbStatus.Text == "No")
                    {
                        CmbStatus.BackColor = Color.Red;
                    }
                }
            }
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
            _intIncNo = SW.SWGetMaxCode("Tbl_NPDPCPLHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
            TxtPlanNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
            TxtPlanDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
            TxtAccYeary.Text = Convert.ToString(SW.STGenAccYear().ToString());
            TxtIncMat.Text = TxtPlanNo.Text;
        }

        public void ChangeRecord(String StrAction)
        {
            try
            {
                String FlagType = "";
                if (StrAction == "Save")
                {
                    CmbStatus.Text = "No";
                    FlagType = "Insert";
                    InsertTable(FlagType);
                }
                else if (StrAction == "Update")
                {
                    FlagType = "Update";
                    InsertTable(FlagType);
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
            DataTable DtInsert1 = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtData1 = new DataTable();

            DataTable DtAllocate = new DataTable();
            DataTable DtAllocate1 = new DataTable();

            string com = TxtLocationCode.Text + TxtPlanNo.Text + '/' + TxtAccYeary.Text;

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("PCPLNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("ProcessNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("ProcessName", typeof(string)));
            DtData.Columns.Add(new DataColumn("MfgType", typeof(string)));


            for (int i = 0; i < FGrdPLCP.Rows.Count - 1; i++)
            {
                if (Convert.ToString(FGrdPLCP[i + 1, 2]) != "")
                {
                    DRow = DtData.NewRow();

                    DRow["PCPLNo"] = com.ToString();
                    DRow["ProcessNo"] = Convert.ToString(FGrdPLCP[i + 1, 1]);
                    DRow["ProcessName"] = Convert.ToString(FGrdPLCP[i + 1, 2]);
                    DRow["MfgType"] = Convert.ToString(FGrdPLCP[i + 1, 3]);

                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }
                SW.SWRowHeaderNocomp(FGrdPLCP);
            }

            DataRow DRow1 = null;
            DtData1.Columns.Add(new DataColumn("PCPLNo", typeof(string)));
            DtData1.Columns.Add(new DataColumn("EmployeeCode", typeof(string)));
            DtData1.Columns.Add(new DataColumn("EmployeeName", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Department", typeof(string)));


            for (int i = 0; i < FGrdCoreTeam.Rows.Count - 1; i++)
            {
                if (Convert.ToString(FGrdCoreTeam[i + 1, 2]) != "")
                {
                    DRow1 = DtData1.NewRow();

                    DRow1["PCPLNo"] = com.ToString();
                    DRow1["EmployeeCode"] = Convert.ToString(FGrdCoreTeam[i + 1, 1]);
                    DRow1["EmployeeName"] = Convert.ToString(FGrdCoreTeam[i + 1, 2]);
                    DRow1["Department"] = Convert.ToString(FGrdCoreTeam[i + 1, 3]);

                    DtData1.Rows.Add(DRow1);
                    DtAllocate1 = DtData1;
                }
                //SW.SWRowHeaderNocomp(FGrdCoreTeam);
            }

            DtAllocate2 = DtData2;
            //DataRow DRow2 = null;
            //DtData2.Columns.Add(new DataColumn("PCPLNo", typeof(string)));
            //DtData2.Columns.Add(new DataColumn("Product", typeof(string)));
            //DtData2.Columns.Add(new DataColumn("CharClass", typeof(string)));
            //DtData2.Columns.Add(new DataColumn("Specification", typeof(string)));
            //DtData2.Columns.Add(new DataColumn("LowerLimit", typeof(string)));
            //DtData2.Columns.Add(new DataColumn("UpperLimit", typeof(string)));
            //DtData2.Columns.Add(new DataColumn("MeasurementTech", typeof(string)));
            //DtData2.Columns.Add(new DataColumn("SampleSize", typeof(string)));
            //DtData2.Columns.Add(new DataColumn("SampleFrequency", typeof(string)));
            //DtData2.Columns.Add(new DataColumn("SampleCntrlMethod", typeof(string)));
            //DtData2.Columns.Add(new DataColumn("SampleReacPlan", typeof(string)));

            //for (int i = 0; i < FGrdSpecification.Rows.Count - 1; i++)
            //{
            //    if (Convert.ToString(FGrdSpecification[i + 1, 2]) != "")
            //    {
            //        DRow2 = DtData2.NewRow();

            //        DRow2["PCPLNo"] = com.ToString();
            //        DRow2["Product"] = Convert.ToString(FGrdSpecification[i + 1, 1]);
            //        DRow2["CharClass"] = Convert.ToString(FGrdSpecification[i + 1, 2]);
            //        DRow2["Specification"] = Convert.ToString(FGrdSpecification[i + 1, 3]);
            //        DRow2["LowerLimit"] = Convert.ToString(FGrdSpecification[i + 1, 4]);
            //        DRow2["UpperLimit"] = Convert.ToString(FGrdSpecification[i + 1, 5]);
            //        DRow2["MeasurementTech"] = Convert.ToString(FGrdSpecification[i + 1, 6]);
            //        DRow2["SampleSize"] = Convert.ToString(FGrdSpecification[i + 1, 7]);
            //        DRow2["SampleFrequency"] = Convert.ToString(FGrdSpecification[i + 1, 8]);
            //        DRow2["SampleCntrlMethod"] = Convert.ToString(FGrdSpecification[i + 1, 9]);
            //        DRow2["SampleReacPlan"] = Convert.ToString(FGrdSpecification[i + 1, 10]);
            //        DtData2.Rows.Add(DRow2);
            //        DtAllocate2 = DtData2;
            //    }
            //    SW.SWRowHeaderNocomp(FGrdSpecification);
            //}
            string Srevflag = "";
            if (ChkRev.Checked == true)
            {
                Srevflag = "1";
            }
            else
            {
                Srevflag = "0";
            }

            DtInsert = BL.InsertPLCP(com.ToString(), TxtLocationCode.Text, TxtAccYeary.Text, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), TxtCustomerCode.Text, TxtPartNo.Text,
                TxtSuppCode.Text, TxtSuppName.Text, TxtContactPerson.Text, TxtContactNo.Text, TxtCustQCDate.Text, TxtCustSupPlanDate.Text, TxtDueDate.Text,
                TxtOtherAppDate.Text, TxtPLCPRemark.Text, TxtPreparedName.Text, TxtCheckedName.Text,
                DtAllocate, DtAllocate1, DtAllocate2, FlagType, TxtPlanNo.Text, SWOT_MFG.MdlAuto.StrUserName, TxtInnPartNo.Text, TxtInnPartName.Text, TxtInnerProcessCode.Text,
                TxtInnerProcessName.Text, CmbStatus.Text,Srevflag, txtCustRev.Text,txtRevDt.Text, textBox3.Text);

            //Error Status
            ErrorResult = BL.checkErrorinDatatable(DtInsert);

            if (ErrorResult == "No Error")
            {
                MessageBox.Show("" + "'" + TxtPlanNo.Text + "'" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                if ((BtnSubmit.Text == "&Update"))
                {
                    if (CmbStatus.Text != "No")
                    {
                        this.Refresh();
                        this.Close();
                        PLCPApproval PLCPApp = new PLCPApproval();
                        PLCPApp.Dock = DockStyle.None;
                        PLCPApp.Location = new Point(1, 0);
                        PLCPApp.StartPosition = FormStartPosition.CenterParent;
                        PLCPApp.BringToFront();
                        PLCPApp.Show();
                    }
                }
                DtData.Rows.Clear();
                FGrdPLCP.Rows.Count = 1;
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("NPD", "PLCP");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid("FillGrid");
                //SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
                TxtPlanDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                FGrdPLCP.Rows.Count = 2;
                FGrdCoreTeam.Rows.Count = 1;
                FGrdSpecification.Rows.Count = 1;
                FGrdCoreTeam.Rows.Count = 2;
                FGrdSpecification.Rows.Count = 2;
                TxtLocationCode.Focus();
                CodeGen();
                TxtPreparedName.Text = MdlAuto.StrUserName;
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }

        }

        public void call()
        {
            StrAction = "Update";
            BtnSubmit.Text = "&Update";
        }
        private void FillGrid(string Event)
        {
            //FlexEditPLCP.Rows.Count = 1;
            //DataSet DS = new DataSet();

            //if (Event == "FillGrid")
            //{
            //    DS = BL.SelectPLCP("", "FillGrid");
            //}

            //if (Event == "Get")
            //{
            //    DS = BL.SelectPLCP("","Get");

            //}
            //else if (Event == "FillGrid1")
            //{
            //    DS = BL.SelectPLCP("","FillGrid1");
            //}

            ////FillData(dt, Event);
            DataSet DS = new DataSet();

            if (Event == "FillGrid")
            {
                FlexEditPLCP.Rows.Count = 1;

                DS = BL.SelectPLCP("", "FillGrid","");
                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        FlexEditPLCP.Rows.Add();
                        //GrdSProcessInput.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                        FlexEditPLCP[i + 1, 1] = DS.Tables[0].Rows[i]["PCPLNo"].ToString();
                        FlexEditPLCP[i + 1, 2] = DS.Tables[0].Rows[i]["PCPLDate"].ToString();
                        FlexEditPLCP[i + 1, 3] = DS.Tables[0].Rows[i]["CustomerCode"].ToString();
                        //FlexEditPLCP[i + 1, 4] = DS.Tables[0].Rows[i]["InnrProcessCode"].ToString();
                        //FlexEditPLCP[i + 1, 5] = DS.Tables[0].Rows[i]["InnrProcessName"].ToString();
                    }
                }
            }
            SW.SWRowHeaderNoComp(FlexEditPLCP);
        }

        private void SFill()
        {
            FlexEditPLCP.Rows.Count = 1;
            DataSet DS = new DataSet();
            DS = BL.SelectPLCP(TxtSEnquiryNo.Text, "Get","");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    FlexEditPLCP.Rows.Add();
                    FlexEditPLCP[i + 1, 1] = DS.Tables[0].Rows[i]["PCPLNo"].ToString();
                    FlexEditPLCP[i + 1, 2] = DS.Tables[0].Rows[i]["PCPLDate"].ToString();
                    FlexEditPLCP[i + 1, 3] = DS.Tables[0].Rows[i]["CustomerCode"].ToString();
                    //FlexEditPLCP[i + 1, 4] = DS.Tables[0].Rows[i]["InnrProcessCode"].ToString();
                    //FlexEditPLCP[i + 1, 5] = DS.Tables[0].Rows[i]["InnrProcessName"].ToString();
                }
            }
            SW.SWRowHeaderNocomp(FlexEditPLCP);

        }
        private void FillData(DataTable dt, String Event)
        {
            try
            {
                FlexEditPLCP.Rows.Count = 1;
                int row = dt.Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        FlexEditPLCP.Rows.Add();
                        if (Event == "FillGrid1")
                        {
                            FlexEditPLCP[i + 1, 0] = dt.Rows[i]["RowNumber"].ToString();
                        }
                        FlexEditPLCP[i + 1, 1] = dt.Rows[i]["EnquiryNo"].ToString();
                        FlexEditPLCP[i + 1, 2] = Convert.ToDateTime(dt.Rows[i]["EnquiryDate"]).ToString("dd/MM/yyyy");
                        FlexEditPLCP[i + 1, 3] = dt.Rows[i]["CustomerCode"].ToString();
                        //FlexEditEnquiry[i + 1, 4] = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", Convert.ToString(FlexEditEnquiry[i + 1, 3]));
                        FlexEditPLCP[i + 1, 4] = dt.Rows[i]["CustomerName"].ToString();
                    }
                }

                if (Event != "FillGrid1")
                {
                    SW.SWRowHeaderNocomp(FlexEditPLCP);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void Callsearch(string _strOpt)
        {

            switch (_strOpt)
            {
                case "Location":
                    SW.SWComSearch("NPD_Callsearch", "LOCATION", "Location", "", "", "", "", "", "", "", "", "");
                    break;
                case "Customer":

                    SW.SWComSearch("NPD_Callsearch", "CUSTENQUIRY", "Customer", "", "", "", "", "", "", "", "", "");

                    break;
                //case "Part":
                //    SW.SWComSearch("MarketingCallsearch", "PARTENQUIRY", "Part", "", "", "", "", "", "", "", "", "");
                //    break;
                case "Filter1":
                    SW.SWComSearch("NPD_Callsearch", "Customer1", "Filter1", TxtSCustCode.Text, DTP4.Text, DTP5.Text, "", "", "", "", "", "");
                    break;
                case "Filter2":
                    SW.SWComSearch("NPD_Callsearch", "Enquiry2", "Filter2", TxtSEnquiryNo.Text, DTP4.Text, DTP5.Text, "", "", "", "", "", "");
                    break;
                case "Part1":
                    SW.SWComSearch("NPD_Callsearch", "PARTENQUIRY1", "Part1", "", "", "", "", "", "", "", "", "");
                    break;
                case "Process":
                    SW.SWComSearch("NPD_Callsearch", "Process", "Process", "", "", "", "", "", "", "", "", "");
                    break;
                case "CheckedBy":
                    SW.SWComSearch("NPD_Callsearch", "Checked", "CheckedBy", "", "", "", "", "", "", "", "", "");
                    break;
                case "Employee":
                    SW.SWComSearch("NPD_Callsearch", "EmployeeMaster", "Employee", TxtPartNo.Text, "", "", "", "", "", "", "", "");
                    break;

                case "PLCP":
                    SW.SWComSearch("NPD_Callsearch", "PLCP", "PLCP", TxtPartNo.Text, "", "", "", "", "", "", "", "");
                    break;


                case "SupplierCode":
                    SW.SWComSearch("NPD_Callsearch", "SupplierNpd", "SupplierCode", TxtPartNo.Text, "", "", "", "", "", "", "", "");
                    break;
            }

        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "SupplierCode":
                        TxtSuppCode.Text = FrmViewNew.listvar;
                        TxtSuppName.Text = FrmViewNew.ListSubVar;
                        break;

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
                    //case "Customer":
                    //    TxtCustomerCode.Text = FrmViewNew.listvar;
                    //    TxtCustName.Text = FrmViewNew.ListSubVar;
                    //    TxtPartNo.Focus();
                    //    break;
                    case "PLCP":
                        TxtPartNo.Text = FrmViewNew.listvar;
                        TxtPartName.Text = FrmViewNew.ListSubVar;
                        TxtCustomerCode.Text = FrmViewNew.ListSubVar1;
                        TxtCustName.Text = FrmViewNew.ListSubVar2;

               //         FGrdPLCP.Rows.Count = 1;
               //String PartNo = TxtPartNo.Text;
               // DataSet DS = new DataSet();
               // DS = BL.SelectPLCP(PartNo, "Process","");
               // int row = DS.Tables[0].Rows.Count;
               // if (row > 0)
               // {
               //     for (int i = 0; i < row; i++)
               //     {
               //         FGrdPLCP.Rows.Add();
               //         FGrdPLCP[i + 1, 1] = DS.Tables[0].Rows[i]["ProcessNo"].ToString();
               //         FGrdPLCP[i + 1, 2] = DS.Tables[0].Rows[i]["ProcessDescription"].ToString();
               //      }
               // }
                //FGrdSpecification.Rows.Count = 1;
                //FGrdSpecification.Rows.Count = 2;
                SW.SWRowHeaderNocomp(FGrdPLCP);
                        break;
               
            
          
                       
                    case "Part1":
                        TxtInnPartNo.Text = FrmViewNew.listvar;
                        TxtInnPartName.Text = FrmViewNew.ListSubVar;
                        break;
                    case "Process":
                        TxtInnerProcessCode.Text = FrmViewNew.listvar;
                        TxtInnerProcessName.Text = FrmViewNew.ListSubVar;
                        break;

                    case "CheckedBy":
                        TxtCheckedName.Text = FrmViewNew.ListSubVar;
                        //TxtInnerProcessName.Text = FrmViewNew.ListSubVar;
                        break;

                    case "Employee":
                         
                       int RowCount = FGrdCoreTeam.RowSel;
                        if (SW.SWFlexGridCheckReapted(FGrdCoreTeam, FrmViewNew.listvar, 1))
                        {
                            RowCount = FGrdCoreTeam.Rows.Count;
                            FGrdCoreTeam[RowCount - 1, 1] = FrmViewNew.listvar;
                            FGrdCoreTeam[RowCount - 1, 2] = FrmViewNew.ListSubVar;
                            FGrdCoreTeam[RowCount - 1, 3] = FrmViewNew.ListSubVar1;
                        }
                        else
                        {
                            MessageBox.Show("This Item Already Exists", SW.strCompanyName);
                        }
                        break;

                    //case "PLCP":

                    //    RowCount = FGrdPLCP.RowSel;

                    //    if (SW.SWFlexGridCheckReapted(FGrdPLCP, FrmViewNew.ListSubVar, 2))
                    //    {
                    //        RowCount = FGrdPLCP.Rows.Count;
                    //        FGrdPLCP[RowCount - 1, 1] = FrmViewNew.listvar;
                    //        FGrdPLCP[RowCount - 1, 2] = FrmViewNew.ListSubVar;
                            
                    //    }
                    //    else
                    //    {
                    //        MessageBox.Show("This Process Name Already Exists", SW.strCompanyName);
                    //    }
                    //    break;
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
            DS = BL.SelectPLCP(EntryNo, "SelectHd","");
            if (DS.Tables[0].Rows.Count > 0)
            {

                // TxtEntryNo.Text = DS.Tables[0].Rows[0]["EntryNo"].ToString();
                TxtLocationCode.Text = DS.Tables[0].Rows[0]["LocationCode"].ToString();
                TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                //TxtAccYeary.Text = DS.Tables[0].Rows[0]["AccYear"].ToString();
                TxtPlanDate.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["PCPLDate"]).ToString("dd/MM/yyyy");
                TxtPartNo.Text = DS.Tables[0].Rows[0]["PartNo"].ToString();
                TxtPartName.Text = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DS.Tables[0].Rows[0]["PartNo"].ToString());
                if (Convert.ToString(DS.Tables[0].Rows[0]["CustQCAppDate"]) != "")
                {
                    TxtPlanDate.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["CustQCAppDate"]).ToString("dd/MM/yyyy");
                }
                else
                {
                    TxtPlanDate.Text = "";
                }

                if (Convert.ToString(DS.Tables[0].Rows[0]["CustQCAppDate"]) != "")
                {
                    TxtCustQCDate.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["CustQCAppDate"]).ToString("dd/MM/yyyy");
                }
                else
                {
                    TxtCustQCDate.Text = "";
                }

                if (Convert.ToString(DS.Tables[0].Rows[0]["SuppPlantAppDate"]) != "")
                {
                    TxtCustSupPlanDate.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["SuppPlantAppDate"]).ToString("dd/MM/yyyy");
                }
                else
                {
                    TxtCustSupPlanDate.Text = "";
                }

                if (Convert.ToString(DS.Tables[0].Rows[0]["OtherAppDate"]) != "")
                {
                    TxtDueDate.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["OtherAppDate"]).ToString("dd/MM/yyyy");
                }
                else
                {
                    TxtDueDate.Text = "";
                }

                if (Convert.ToString(DS.Tables[0].Rows[0]["OtherAppDate1"]) != "")
                {
                    TxtOtherAppDate.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["OtherAppDate1"]).ToString("dd/MM/yyyy");
                }
                else
                {
                    TxtOtherAppDate.Text = "";
                }
                TxtPLCPRemark.Text = DS.Tables[0].Rows[0]["Remarks"].ToString();
                TxtPreparedName.Text = DS.Tables[0].Rows[0]["PreparedBy"].ToString();
                TxtCheckedName.Text = DS.Tables[0].Rows[0]["CheckedBy"].ToString();
                TxtSuppCode.Text = DS.Tables[0].Rows[0]["SupplierCode"].ToString();
                TxtSuppName.Text = DS.Tables[0].Rows[0]["SupplierName"].ToString();
                TxtContactNo.Text = DS.Tables[0].Rows[0]["ContactNo"].ToString();
                TxtCustomerCode.Text = DS.Tables[0].Rows[0]["CustomerCode"].ToString();
                TxtCustName.Text = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", TxtCustomerCode.Text);
               
                TxtContactPerson.Text = DS.Tables[0].Rows[0]["ContactPerson"].ToString();
                CmbStatus.Text = DS.Tables[0].Rows[0]["Status"].ToString();

            }
        }




        public void DisplayDtTable(String EntryNo)
        {
            try
            {
                FGrdPLCP.Rows.Count = 1;
                // string str = Convert.ToString(GrdCustEntry.CurrentRow.Cells[0].Value);
                DataSet DS = new DataSet();
                DS = BL.SelectPLCP(EntryNo, "SelectDt", "");
                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    //FGrdPLCP.Rows.Add();
                    for (int i = 0; i < row; i++)
                    {
                        FGrdPLCP.Rows.Add();
                        FGrdPLCP[i + 1, 1] = DS.Tables[0].Rows[i]["ProcessNo"].ToString();
                        FGrdPLCP[i + 1, 2] = DS.Tables[0].Rows[i]["ProcessName"].ToString();
                        FGrdPLCP[i + 1, 3] = DS.Tables[0].Rows[i]["MfgType"].ToString();
                        FGrdPLCP[i + 1, 4] = "Click";


                    }
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
            SW.SWRowHeaderNoComp(FGrdPLCP);
        }

        //public void DisplayDtTable(String EntryNo)
        //{
        //    try
        //    {
        //        // Clear previous rows but keep header
        //        FGrdPLCP.Rows.Count = 1;
        
        //        DataSet DS = BL.SelectPLCP(EntryNo, "SelectDt", "");
        //        int row = DS.Tables[0].Rows.Count;
        
        //        for (int i = 0; i < row; i++)
        //        {
        //            int newRow = FGrdPLCP.Rows.Count;
        //            FGrdPLCP.Rows.Add();
        //            FGrdPLCP[newRow, 1] = DS.Tables[0].Rows[i]["ProcessNo"].ToString();
        //            FGrdPLCP[newRow, 2] = DS.Tables[0].Rows[i]["ProcessName"].ToString();
        //            FGrdPLCP[newRow, 3] = DS.Tables[0].Rows[i]["MfgType"].ToString();
        //            FGrdPLCP[newRow, 4] = "Click";
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //    SW.SWRowHeaderNoComp(FGrdPLCP);
        //}

        public void DisplayDtTable1(String EntryNo)
        {
            try
            {
                FGrdCoreTeam.Rows.Count = 1;
                // string str = Convert.ToString(GrdCustEntry.CurrentRow.Cells[0].Value);
                DataSet DS = new DataSet();
                DS = BL.SelectPLCP(EntryNo, "SelectCoreDt","");
                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    //FGrdCoreTeam.Rows.Add();
                    for (int i = 0; i < row; i++)
                    {
                        FGrdCoreTeam.Rows.Add();
                        FGrdCoreTeam[i + 1, 1] = DS.Tables[0].Rows[i]["EmployeeCode"].ToString();
                        FGrdCoreTeam[i + 1, 2] = DS.Tables[0].Rows[i]["EmployeeName"].ToString();
                        FGrdCoreTeam[i + 1, 3] = DS.Tables[0].Rows[i]["Department"].ToString();


                    }
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
            SW.SWRowHeaderNoComp(FGrdCoreTeam);
        }
        //public void DisplayDtTable1(String EntryNo)
        //{
        //    try
        //    {
        //        // Clear previous rows but keep header
        //        FGrdCoreTeam.Rows.Count = 1;

        //        DataSet DS = BL.SelectPLCP(EntryNo, "SelectCoreDt", "");
        //        int row = DS.Tables[0].Rows.Count;

        //        for (int i = 0; i < row; i++)
        //        {
        //            int newRow = FGrdCoreTeam.Rows.Count;
        //            FGrdCoreTeam.Rows.Add();
        //            FGrdCoreTeam[newRow, 1] = DS.Tables[0].Rows[i]["EmployeeCode"].ToString();
        //            FGrdCoreTeam[newRow, 2] = DS.Tables[0].Rows[i]["EmployeeName"].ToString();
        //            FGrdCoreTeam[newRow, 3] = DS.Tables[0].Rows[i]["Department"].ToString();
        //        }
        //    }
        //    catch (Exception ex)
        //    {
               // MessageBox.Show(ex.Message.ToString());
          //  }
          //  SW.SWRowHeaderNoComp(FGrdCoreTeam);
     //   }

        public void DisplayDtTable2(String EntryNo)
        {
            try
            {
                FGrdSpecification.Rows.Count = 1;
                // string str = Convert.ToString(GrdCustEntry.CurrentRow.Cells[0].Value);
                DataSet DS = new DataSet();
                DS = BL.SelectPLCP(EntryNo, "SelectDt1", "");
                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    //FGrdSpecification.Rows.Add();
                    for (int i = 0; i < row; i++)
                    {
                        FGrdSpecification.Rows.Add();
                        FGrdSpecification[i + 1, 1] = DS.Tables[0].Rows[i]["Product"].ToString();
                        FGrdSpecification[i + 1, 2] = DS.Tables[0].Rows[i]["Process"].ToString();
                        FGrdSpecification[i + 1, 3] = DS.Tables[0].Rows[i]["CharClass"].ToString();
                        FGrdSpecification[i + 1, 4] = DS.Tables[0].Rows[i]["Specification"].ToString();
                        FGrdSpecification[i + 1, 9] = DS.Tables[0].Rows[i]["LowerLimit"].ToString();
                        FGrdSpecification[i + 1, 11] = DS.Tables[0].Rows[i]["UpperLimit"].ToString();
                        FGrdSpecification[i + 1, 12] = DS.Tables[0].Rows[i]["MeasurementTech"].ToString();
                        FGrdSpecification[i + 1, 18] = DS.Tables[0].Rows[i]["SampleSize"].ToString();
                        FGrdSpecification[i + 1, 19] = DS.Tables[0].Rows[i]["SampleFrequency"].ToString();
                        FGrdSpecification[i + 1, 20] = DS.Tables[0].Rows[i]["SampleCntrlMethod"].ToString();
                        FGrdSpecification[i + 1, 21] = DS.Tables[0].Rows[i]["SampleReacPlan"].ToString();
                        FGrdSpecification[i + 1, 6] = DS.Tables[0].Rows[i]["TMinSign"].ToString();
                        FGrdSpecification[i + 1, 10] = DS.Tables[0].Rows[i]["TMaxSign"].ToString();
                        FGrdSpecification[i + 1, 22] = DS.Tables[0].Rows[i]["CorrectiveAction"].ToString();

                    }
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
            SW.SWRowHeaderNoComp(FGrdSpecification);
            //int CurrentRow = FGrdPLCP.RowSel;
            //try
            //{

            //    DtData2 = BL.SelectNPDPLCP(EntryNo, "SelectDt1", "");

            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }
        //public void DisplayDtTable2(String EntryNo)
        //{
        //    try
        //    {
        //        // Fetch data into DtData2
        //        DtData2 = BL.SelectNPDPLCP(EntryNo, "SelectDt1", "");

        //        // Bind directly to the grid
        //        FGrdSpecification.DataSource = DtData2;

        //        // Optional: reset row headers if needed
        //        SW.SWRowHeaderNoComp(FGrdSpecification);
        //    }
        //    catch (Exception ex)
        //    {
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}


        private void FrmPLCP_FormClosing(object sender, FormClosingEventArgs e)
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
            SW.SetFunctionalrights("NPD", "PLCP");
            e.Cancel = true;
            // SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");
        }

        private void FrmPLCP_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("NPD", "PLCP");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            SW.SWDatePicker(this);
            SW.SWFormColor(this);
            SW.SWLabelColor(this);
            //CmbStatus.Visible = false;
            CmbStatus.Text = "No";

            FGrdPLCP.Visible = true;
            groupBox1.Visible = true;
            SW.SWFormButtonStatus(this, "");

            //SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);

            CmbPageSize.SelectedIndex = 0;
            //TxtAccYeary.Text = Convert.ToString(DateTime.Now.Year);
            //DtData1.Columns.Add(new DataColumn("PCPLNo", typeof(string)));
            //DtData1.Columns.Add(new DataColumn("ProcessNo", typeof(string)));
            //DtData1.Columns.Add(new DataColumn("ProcessName", typeof(string)));
            //DtData1.Columns.Add(new DataColumn("MfgType", typeof(string)));


            DtData2.Columns.Add(new DataColumn("PCPLNo", typeof(string)));
            DtData2.Columns.Add(new DataColumn("InnrPartNo", typeof(string)));
            DtData2.Columns.Add(new DataColumn("InnrPartName", typeof(string)));
            DtData2.Columns.Add(new DataColumn("InnrProcessCode", typeof(string)));
            DtData2.Columns.Add(new DataColumn("InnrProcessName", typeof(string)));
            DtData2.Columns.Add(new DataColumn("Product", typeof(string)));
            DtData2.Columns.Add(new DataColumn("Process", typeof(string)));
            DtData2.Columns.Add(new DataColumn("CharClass", typeof(string)));
            DtData2.Columns.Add(new DataColumn("Specification", typeof(string)));
            DtData2.Columns.Add(new DataColumn("TMinSign", typeof(string)));
            DtData2.Columns.Add(new DataColumn("LowerLimit", typeof(string)));
            DtData2.Columns.Add(new DataColumn("TMaxSign", typeof(string)));
            DtData2.Columns.Add(new DataColumn("UpperLimit", typeof(string)));
            DtData2.Columns.Add(new DataColumn("MeasurementTech", typeof(string)));
            DtData2.Columns.Add(new DataColumn("SampleSize", typeof(string)));
            DtData2.Columns.Add(new DataColumn("SampleFrequency", typeof(string)));
            DtData2.Columns.Add(new DataColumn("SampleCntrlMethod", typeof(string)));
            DtData2.Columns.Add(new DataColumn("SampleReacPlan", typeof(string)));
            DtData2.Columns.Add(new DataColumn("CorrectiveAction", typeof(string)));


            ////// DtData1
            ////if (!DtData1.Columns.Contains("PCPLNo"))
            ////    DtData1.Columns.Add("PCPLNo", typeof(string));
            ////if (!DtData1.Columns.Contains("ProcessNo"))
            ////    DtData1.Columns.Add("ProcessNo", typeof(string));
            ////if (!DtData1.Columns.Contains("ProcessName"))
            ////    DtData1.Columns.Add("ProcessName", typeof(string));
            ////if (!DtData1.Columns.Contains("MfgType"))
            ////    DtData1.Columns.Add("MfgType", typeof(string));

            ////// DtData2
            ////if (!DtData2.Columns.Contains("PCPLNo"))
            ////    DtData2.Columns.Add("PCPLNo", typeof(string));
            ////if (!DtData2.Columns.Contains("InnrPartNo"))
            ////    DtData2.Columns.Add("InnrPartNo", typeof(string));
            ////if (!DtData2.Columns.Contains("InnrPartName"))
            ////    DtData2.Columns.Add("InnrPartName", typeof(string));
            ////if (!DtData2.Columns.Contains("InnrProcessCode"))
            ////    DtData2.Columns.Add("InnrProcessCode", typeof(string));
            ////if (!DtData2.Columns.Contains("InnrProcessName"))
            ////    DtData2.Columns.Add("InnrProcessName", typeof(string));
            ////if (!DtData2.Columns.Contains("Product"))
            ////    DtData2.Columns.Add("Product", typeof(string));
            ////if (!DtData2.Columns.Contains("Process"))
            ////    DtData2.Columns.Add("Process", typeof(string));
            ////if (!DtData2.Columns.Contains("CharClass"))
            ////    DtData2.Columns.Add("CharClass", typeof(string));
            ////if (!DtData2.Columns.Contains("Specification"))
            ////    DtData2.Columns.Add("Specification", typeof(string));
            ////if (!DtData2.Columns.Contains("TMinSign"))
            ////    DtData2.Columns.Add("TMinSign", typeof(string));
            ////if (!DtData2.Columns.Contains("LowerLimit"))
            ////    DtData2.Columns.Add("LowerLimit", typeof(string));
            ////if (!DtData2.Columns.Contains("TMaxSign"))
            ////    DtData2.Columns.Add("TMaxSign", typeof(string));
            ////if (!DtData2.Columns.Contains("UpperLimit"))
            ////    DtData2.Columns.Add("UpperLimit", typeof(string));
            ////if (!DtData2.Columns.Contains("MeasurementTech"))
            ////    DtData2.Columns.Add("MeasurementTech", typeof(string));
            ////if (!DtData2.Columns.Contains("SampleSize"))
            ////    DtData2.Columns.Add("SampleSize", typeof(string));
            ////if (!DtData2.Columns.Contains("SampleFrequency"))
            ////    DtData2.Columns.Add("SampleFrequency", typeof(string));
            ////if (!DtData2.Columns.Contains("SampleCntrlMethod"))
            ////    DtData2.Columns.Add("SampleCntrlMethod", typeof(string));
            ////if (!DtData2.Columns.Contains("SampleReacPlan"))
            ////    DtData2.Columns.Add("SampleReacPlan", typeof(string));



            TxtLocationCode.Focus();
            FillGrid("FillGrid");
            CmbPageSize.SelectedIndex = 0;
            //FGrdSpecification.Rows.Count = 1;
            //FGrdSpecification.Rows.Count = 2;
            //FGrdCoreTeam.Rows.Count = 1;
            //FGrdCoreTeam.Rows.Count = 2;
            //FGrdPLCP.Rows.Count = 1;
            //FGrdPLCP.Rows.Count = 2;
            ////FillGrid("FillGrid1");
            TxtPageNo.Text = "1";
            TxtPlanDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            //CodeGen();
            if (TxtPlanNo.Text == "")
            {
                CodeGen();
            }
            SW.SWRowHeaderNocomp(FGrdCoreTeam);
            SW.SWRowHeaderNocomp(FGrdPLCP);
            SW.SWRowHeaderNocomp(FGrdSpecification);
            TxtPreparedName.Text = MdlAuto.StrUserName;
        }
        //private void FrmPLCP_Load(object sender, EventArgs e)
        //{
        //    try
        //    {
        //        // Setup form appearance and rights
        //        SW.SetFunctionalrights("NPD", "PLCP");
        //        StrAction = "Save";
        //        SW.SWFormButtonStatus(this, "Save");
        //        SW.SWDatePicker(this);
        //        SW.SWFormColor(this);
        //        SW.SWLabelColor(this);

        //        CmbStatus.Text = "No";
        //        FGrdPLCP.Visible = true;
        //        groupBox1.Visible = true;
        //        SW.SWFormButtonStatus(this, ""); // Reset button status

        //        // Page size dropdown default
        //        CmbPageSize.SelectedIndex = 0;

        //        // Ensure DtData1 has required columns
        //        if (!DtData1.Columns.Contains("PCPLNo")) DtData1.Columns.Add("PCPLNo", typeof(string));
        //        if (!DtData1.Columns.Contains("ProcessNo")) DtData1.Columns.Add("ProcessNo", typeof(string));
        //        if (!DtData1.Columns.Contains("ProcessName")) DtData1.Columns.Add("ProcessName", typeof(string));
        //        if (!DtData1.Columns.Contains("MfgType")) DtData1.Columns.Add("MfgType", typeof(string));

        //        // Ensure DtData2 has required columns
        //        if (!DtData2.Columns.Contains("PCPLNo")) DtData2.Columns.Add("PCPLNo", typeof(string));
        //        if (!DtData2.Columns.Contains("InnrPartNo")) DtData2.Columns.Add("InnrPartNo", typeof(string));
        //        if (!DtData2.Columns.Contains("InnrPartName")) DtData2.Columns.Add("InnrPartName", typeof(string));
        //        if (!DtData2.Columns.Contains("InnrProcessCode")) DtData2.Columns.Add("InnrProcessCode", typeof(string));
        //        if (!DtData2.Columns.Contains("InnrProcessName")) DtData2.Columns.Add("InnrProcessName", typeof(string));
        //        if (!DtData2.Columns.Contains("Product")) DtData2.Columns.Add("Product", typeof(string));
        //        if (!DtData2.Columns.Contains("Process")) DtData2.Columns.Add("Process", typeof(string));
        //        if (!DtData2.Columns.Contains("CharClass")) DtData2.Columns.Add("CharClass", typeof(string));
        //        if (!DtData2.Columns.Contains("Specification")) DtData2.Columns.Add("Specification", typeof(string));
        //        if (!DtData2.Columns.Contains("TMinSign")) DtData2.Columns.Add("TMinSign", typeof(string));
        //        if (!DtData2.Columns.Contains("LowerLimit")) DtData2.Columns.Add("LowerLimit", typeof(string));
        //        if (!DtData2.Columns.Contains("TMaxSign")) DtData2.Columns.Add("TMaxSign", typeof(string));
        //        if (!DtData2.Columns.Contains("UpperLimit")) DtData2.Columns.Add("UpperLimit", typeof(string));
        //        if (!DtData2.Columns.Contains("MeasurementTech")) DtData2.Columns.Add("MeasurementTech", typeof(string));
        //        if (!DtData2.Columns.Contains("SampleSize")) DtData2.Columns.Add("SampleSize", typeof(string));
        //        if (!DtData2.Columns.Contains("SampleFrequency")) DtData2.Columns.Add("SampleFrequency", typeof(string));
        //        if (!DtData2.Columns.Contains("SampleCntrlMethod")) DtData2.Columns.Add("SampleCntrlMethod", typeof(string));
        //        if (!DtData2.Columns.Contains("SampleReacPlan")) DtData2.Columns.Add("SampleReacPlan", typeof(string));

        //        // ✅ Clear existing data safely
        //        DtData1.Rows.Clear();
        //        DtData2.Rows.Clear();

        //        // ✅ Rebind grids safely (no manual row count modification)
        //        FGrdPLCP.DataSource = DtData1;
        //        FGrdSpecification.DataSource = DtData2;

        //        // Fill main grid after reset
        //        FillGrid("FillGrid");

        //        // Default page/date
        //        TxtPageNo.Text = "1";
        //        TxtPlanDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");

        //        // Auto generate code
        //        CodeGen();

        //        // Set row headers
        //        SW.SWRowHeaderNocomp(FGrdPLCP);
        //        SW.SWRowHeaderNocomp(FGrdSpecification);

        //        TxtPreparedName.Text = MdlAuto.StrUserName;
        //        TxtLocationCode.Focus();
        //    }
        //    catch (Exception ex)
        //    {
        //        MessageBox.Show("Error in FrmPLCP_Load: " + ex.Message);
        //    }
        //}

        private void FillInnerGrid(DataTable DataTab, string st)
        {
            try
            {
                int CurrentRow = FGrdPLCP.RowSel;
                if (Convert.ToString(FGrdPLCP[CurrentRow, 1]) != string.Empty)
                {
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtData2")
                    {
                        //    InnerDataDel(DtData2);
                        FGrdSpecification.Rows.Count = 1;
                        //FGrdSpecification.Rows.Count = 2;
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData2.Rows[inti]["PCPLNo"].ToString() == TxtLocationCode.Text + TxtPlanNo.Text + "/" + TxtAccYeary.Text.Trim()) & (DtData2.Rows[inti]["InnrProcessCode"].ToString() == Convert.ToString(FGrdPLCP[CurrentRow, 1])))
                            {
                                FGrdSpecification.Rows.Add();
                                TxtInnPartNo.Text = DataTab.Rows[inti]["InnrPartNo"].ToString();
                                TxtInnPartName.Text = DataTab.Rows[inti]["InnrPartName"].ToString();
                                TxtInnerProcessCode.Text = DataTab.Rows[inti]["InnrProcessCode"].ToString();
                                TxtInnerProcessName.Text = DataTab.Rows[inti]["InnrProcessName"].ToString();

                                FGrdSpecification[intr + 1, 1] = DataTab.Rows[inti]["Product"].ToString();
                                FGrdSpecification[intr + 1, 2] = DataTab.Rows[inti]["Process"].ToString();
                                FGrdSpecification[intr + 1, 3] = DataTab.Rows[inti]["CharClass"].ToString();
                                FGrdSpecification[intr + 1, 4] = DataTab.Rows[inti]["Specification"].ToString();
                                FGrdSpecification[intr + 1, 6] = DataTab.Rows[inti]["TMinSign"].ToString();
                                FGrdSpecification[intr + 1, 9] = DataTab.Rows[inti]["LowerLimit"].ToString();
                                FGrdSpecification[intr + 1, 10] = DataTab.Rows[inti]["TMaxSign"].ToString();

                                FGrdSpecification[intr + 1, 11] = DataTab.Rows[inti]["UpperLimit"].ToString();
                                FGrdSpecification[intr + 1, 12] = DataTab.Rows[inti]["MeasurementTech"].ToString();
                                FGrdSpecification[intr + 1, 18] = DataTab.Rows[inti]["SampleSize"].ToString();
                                FGrdSpecification[intr + 1, 19] = DataTab.Rows[inti]["SampleFrequency"].ToString();
                                FGrdSpecification[intr + 1, 20] = DataTab.Rows[inti]["SampleCntrlMethod"].ToString();
                                FGrdSpecification[intr + 1, 21] = DataTab.Rows[inti]["SampleReacPlan"].ToString();
                                FGrdSpecification[intr + 1, 22] = DataTab.Rows[inti]["CorrectiveAction"].ToString();

                                intr += 1;
                            }
                            else
                            {
                                if (BtnSubmit.Text == "&Submit")
                                {
                                    FGrdSpecification.Rows.Count = 2;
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



        private void FGrdPLCP_Click(object sender, EventArgs e)
        {
            int CurrentRow = FGrdPLCP.RowSel;
            if ((FGrdPLCP.ColSel == 4))
            {
                TxtInnPartNo.Text = TxtPartNo.Text;
                TxtInnPartName.Text = TxtPartName.Text;
                TxtInnerProcessCode.Text = Convert.ToString(FGrdPLCP[CurrentRow, 1]);
                TxtInnerProcessName.Text = Convert.ToString(FGrdPLCP[CurrentRow, 2]);
                TxtInnPartNo.Visible = true;
                TxtInnPartName.Visible = true;
                TxtInnerProcessCode.Visible = true;
                TxtInnerProcessName.Visible = true;
                groupBox1.Visible = true;
                FGrdPLCP.Visible = false;
                FGrdSpecification.Visible = true;
                //groupBox4.Visible = false;
                InnerPanel.Visible = true;
                FGrdCoreTeam.Visible = false;
                //label11.Visible = false;
                tabControl1.Visible = false;
                //FGrdSpecification.Rows.Count = 1;
                //FGrdSpecification.Rows.Count = 2;


                if (StrAction == "Save")
                {
                    if (!string.IsNullOrEmpty(Convert.ToString(FGrdPLCP[CurrentRow, 1])))
                    {
                        if (DtData2.Rows.Count >= 1)
                        {
                            FillInnerGrid(DtData2, "DtData2");

                        }

                    }
                }

                else if (StrAction == "Update")
                {
                    if (DtData2.Rows.Count >= 1)
                    {
                        //String EntryNo = TxtLocationCode.Text + TxtPlanNo.Text + '/' + TxtAccYear.Text;
                        //DtData2 = BL.SelectNPDPLCP(EntryNo, "SelectDt1", Convert.ToString(FGrdPLCP[CurrentRow, 1]));
                        FillInnerGrid(DtData2, "DtData2");
                    }
                }
            }

        }
        //private void FGrdPLCP_Click(object sender, EventArgs e)
        //{
        //    try
        //    {
        //        int CurrentRow = FGrdPLCP.RowSel;

        //        // Only act when the 4th column (Click) is selected
        //        if (FGrdPLCP.ColSel == 4 && CurrentRow > 0)
        //        {
        //            // Fill text boxes with selected row data
        //            TxtInnPartNo.Text = TxtPartNo.Text;
        //            TxtInnPartName.Text = TxtPartName.Text;
        //            TxtInnerProcessCode.Text = Convert.ToString(FGrdPLCP[CurrentRow, 1]);
        //            TxtInnerProcessName.Text = Convert.ToString(FGrdPLCP[CurrentRow, 2]);

        //            // Show/hide relevant controls
        //            TxtInnPartNo.Visible = true;
        //            TxtInnPartName.Visible = true;
        //            TxtInnerProcessCode.Visible = true;
        //            TxtInnerProcessName.Visible = true;
        //            groupBox1.Visible = true;
        //            FGrdPLCP.Visible = false;
        //            FGrdSpecification.Visible = true;
        //            InnerPanel.Visible = true;
        //            FGrdCoreTeam.Visible = false;
        //            tabControl1.Visible = false;

        //            // Prepare parameters for fetching data
        //            string entryNo = TxtLocationCode.Text + TxtPlanNo.Text + "/" + TxtAccYeary.Text;
        //            string processNo = Convert.ToString(FGrdPLCP[CurrentRow, 1]);

        //            // Fetch data from the database
        //            DtData2 = BL.SelectNPDPLCP(entryNo, "SelectDt1", processNo);

        //            // Bind the fetched data to the grid
        //            FGrdSpecification.DataSource = DtData2;

        //            // Optional: update row headers
        //            SW.SWRowHeaderNoComp(FGrdSpecification);

        //            // Call FillInnerGrid to process/display data in the grid
        //            FillInnerGrid(DtData2, "DtData2");
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        MessageBox.Show("Error in PLCP Click: " + ex.Message);
        //    }
        //}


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
                            if (FlexEditPLCP.ColSel == 6)
                            {
                                SW.SetFunctionalrights("NPD", "PLCP");
                                //  MonthlySchedule_Activated("", e);
                                StrAction = "Update";
                                if (TxtPlanNo.Text != "")
                                {
                                    ChkRev.Visible = true;
                                }
                                BtnSubmit.Text = "&Update";
                                string sp = Convert.ToString(FlexEditPLCP[CurrentRow, 1]);
                                string sp1 = Convert.ToString(FlexEditPLCP[CurrentRow, 4]);
                                string[] sps;
                                sps = sp.Split("/".ToCharArray());
                                TxtPlanNo.Text = Convert.ToString(FlexEditPLCP[CurrentRow, 1]).Substring(sps[0].Length - 5, 5);
                                TxtAccYeary.Text = sps[1];
                                //TxtSchAcc.Text = sps[1];
                                DisplayHeaderTable(sp);
                                DisplayDtTable(sp);
                                DisplayDtTable1(sp);
                                DisplayDtTable2(sp);
                                //DisplayInner(sp,"SelectInner");
                                TbPLCP.SelectedTab = Add;
                                SW.SWFormButtonStatus(this, "Update");
                                TbPLCP.Focus();
                                FlexEditPLCP.Col = 1;
                                TxtPreparedName.Text = MdlAuto.StrUserName;
                            }
                            else if (FlexEditPLCP.ColSel == 7)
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
                                        String StrDeleteErrorResult;
                                        DataTable DeleteDtData = new DataTable();
                                        DeleteDtData = BL.DeletePLCP(Convert.ToString(FlexEditPLCP[CurrentRow, 1]), "Delete","");

                                        StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                        //if (StrDeleteErrorResult == "547")
                                        //{
                                        //    MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                        //}
                                        //else if (StrDeleteErrorResult == "No Error")
                                        //{
                                        //    MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                            TxtSEnquiryNo.Clear();
                                            FillGrid("FillGrid");
                                            DtData.Rows.Clear();
                                            DtData1.Rows.Clear();
                                            FlexEditPLCP.Rows.Count = 1;
                                            FGrdSpecification.Rows.Count = 1;
                                            SW.SWCntrlsClear(this);
                                            StrAction = "Save";
                                            SW.SWFormButtonStatus(this, "Save");
                                            FGrdPLCP.Rows.Count = 2;
                                            int Row = FGrdPLCP.Row;
                                            FGrdPLCP[Row, 4] = "Click";
                                            //SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
                                            DTP4.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                                            TxtPreparedName.Text = MdlAuto.StrUserName;

                                        }
                                        else
                                        {
                                            MessageBox.Show("This Entry Already Deleted", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                            FillGrid("FillGrid");
                                            StrAction = "Save";
                                            SW.SWFormButtonStatus(this, "Save");
                                        }
                                    }

                                    //}
                                }
                            }

                        }
                    }
                //}

            //}
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayInner(String EntryNo, string FlagType)
        {
            DtData2 = BL.SelectNPDPLCP(EntryNo, "SelectDt1", "");

        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PLCP");
                FrmV.ShowDialog(this);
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
                Callsearch("Customer");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PLCP");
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
                Callsearch("PLCP");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PLCP");
                FrmV.ShowDialog(this);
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
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PLCP");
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
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PLCP");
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PLCP");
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

        private void TxtCustomerCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            //    {
            //        Callsearch("Customer");
            //        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PLCP");
            //        FrmV.ShowDialog(this);
            //        e.Handled = true;
            //    }
            //    e.Handled = true;
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtPartNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("PLCP");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PLCP");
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

        private void TxtSEnquiryNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Filter1");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PLCP");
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PLCP");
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
                    CmbStatus.Text = "No";
                }
                else
                {
                    StrAction = "Update";
                    //if (ChkRev.Checked == false)
                    //{
                    //    if (check() == true)
                    //    {
                    //        MessageBox.Show("Please click the Revision", SW.strCompanyName);
                    //        return;
                    //    }
                    //}
                    if (ChkRev.Checked == true && textBox3.Text == "")
                    {
                        MessageBox.Show("Revision Reason Should Be Must", SW.strCompanyName);
                        textBox3.Focus();
                        return;
                    }

                }
                if (TxtLocationCode.Text == "")
                {
                    MessageBox.Show("Location Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtLocationCode.Focus();
                    return;
                }
                if (TxtCustomerCode.Text == "")
                {
                    MessageBox.Show("CustomerCode Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtCustomerCode.Focus();
                    return;
                }
                if (TxtPartNo.Text == "")
                {
                    MessageBox.Show("PartNo Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtPartNo.Focus();
                    return;
                }
                //if (TxtSuppCode.Text == "")
                //{
                //    MessageBox.Show("SupplierCode Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                //    TxtSuppCode.Focus();
                //    return;
                //}
                else
                {
                    //if (SW.ValidateForm(this))
                    //{
                    if (SW.SWFlxGridValidate(FGrdPLCP))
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
                    TxtInnPartNo.Clear();
                    TxtInnPartName.Clear();
                    TxtInnerProcessCode.Clear();
                    TxtInnerProcessName.Clear();
                    FGrdCoreTeam.Rows.Count = 1;
                    FGrdCoreTeam.Rows.Count = 2;
                    FGrdPLCP.Rows.Count = 1;
                    FGrdPLCP.Rows.Count = 2;
                    FGrdSpecification.Rows.Count = 1;
                    FGrdSpecification.Rows.Count = 2;
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    FillGrid("FillGrid");
                    TxtPreparedName.Text = MdlAuto.StrUserName;
                    //AutoGen();
                    TxtLocationCode.Focus();
                    CmbStatus.Text = "No";
                    ChkRev.Visible = false;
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
        //private void BtnCancel_Click(object sender, EventArgs e)
        //{
        //    try
        //    {
        //        StrAction = "Cancel";
        //        if (SW.SWCallSave(this, StrAction))
        //        {
        //            StrAction = "Cancel";
        //            SW.SWFormButtonStatus(this, StrAction);
        //            SW.SWCntrlsClear(this);

        //            // Clear textboxes
        //            TxtInnPartNo.Clear();
        //            TxtInnPartName.Clear();
        //            TxtInnerProcessCode.Clear();
        //            TxtInnerProcessName.Clear();

        //            // ✅ Clear DataTables instead of manually setting Row.Count
        //            if (DtData1 != null) DtData1.Rows.Clear();
        //            if (DtData2 != null) DtData2.Rows.Clear();

        //            // ✅ Rebind grids safely
        //            FGrdPLCP.DataSource = DtData1;
        //            FGrdSpecification.DataSource = DtData2;

        //            BtnSubmit.Text = "&Submit";
        //            StrAction = "Save";

        //            // Refill main grid
        //            FillGrid("FillGrid");

        //            TxtPreparedName.Text = MdlAuto.StrUserName;
        //            TxtLocationCode.Focus();
        //            CmbStatus.Text = "No";
        //        }
        //    }
        //    catch (Exception ex)
        //    {
                //MessageBox.Show("Error in BtnCancel_Click: " + ex.Message);
           // }
        //}


        private void BtnOk_Click(object sender, EventArgs e)
        {
            InnerDataDel(DtData2);
            for (int i = 0; i < FGrdSpecification.Rows.Count - 1; i++)
            {
                string com = TxtLocationCode.Text + TxtPlanNo.Text + "/" + TxtAccYeary.Text;
                DRow2 = DtData2.NewRow();
                //DtData1.Rows.Clear();
                int CurrentRow = FGrdSpecification.RowSel;
                DRow2["PCPLNo"] = Convert.ToString(com);
                //DRow2["ProcessNo"] = Convert.ToString(FGrdPLCP[CurrentRow, 1]);
                //DRow2["ProcessName"] = Convert.ToString(FGrdPLCP[CurrentRow, 2]);
                DRow2["InnrPartNo"] = TxtInnPartNo.Text;
                DRow2["InnrPartName"] = TxtInnPartName.Text;
                DRow2["InnrProcessCode"] = TxtInnerProcessCode.Text;
                DRow2["InnrProcessName"] = TxtInnerProcessName.Text;

                DRow2["Product"] = Convert.ToString(FGrdSpecification[i + 1, 1]);
                DRow2["Process"] = Convert.ToString(FGrdSpecification[i + 1, 2]);
                DRow2["CharClass"] = Convert.ToString(FGrdSpecification[i + 1, 3]);
                DRow2["Specification"] = Convert.ToString(FGrdSpecification[i + 1, 4]);
                DRow2["TMinSign"] = Convert.ToString(FGrdSpecification[i + 1, 6]);
                DRow2["LowerLimit"] = Convert.ToString(FGrdSpecification[i + 1, 9]);
                DRow2["TMaxSign"] = Convert.ToString(FGrdSpecification[i + 1, 10]);
                DRow2["UpperLimit"] = Convert.ToString(FGrdSpecification[i + 1, 11]);
                DRow2["MeasurementTech"] = Convert.ToString(FGrdSpecification[i + 1, 12]);
                DRow2["SampleSize"] = Convert.ToString(FGrdSpecification[i + 1, 18]);
                DRow2["SampleFrequency"] = Convert.ToString(FGrdSpecification[i + 1, 19]);
                DRow2["SampleCntrlMethod"] = Convert.ToString(FGrdSpecification[i + 1, 20]);
                DRow2["SampleReacPlan"] = Convert.ToString(FGrdSpecification[i + 1, 21]);
                DRow2["CorrectiveAction"] = Convert.ToString(FGrdSpecification[i + 1, 22]);

                DtData2.Rows.Add(DRow2);
                DtAllocate2 = DtData2;

            }

            //int selectedRow = FGrdSpecification.Row;
            //DataSet DS = new DataSet();
            //DataTable DtData2 = new DataTable();
            //DataTable DtAllocate2 = new DataTable();
            //DataRow DRow2 = null;
            //string com = TxtLocationCode.Text + TxtPlanNo.Text + '/' + TxtAccYear.Text;
            //DS = BL.SelectPLCP("", "SelectDt1");
            //int row = DS.Tables[0].Rows.Count;
            //if (row > 0)
            //{
            //    FGrdSpecification.Rows.Add();
            //    for (int i = 0; i < row; i++)
            //    {
            //        FGrdSpecification.Rows.Add();
            //        FGrdSpecification[i + 1, 1] = DS.Tables[0].Rows[i]["Product"].ToString();
            //        FGrdSpecification[i + 1, 2] = DS.Tables[0].Rows[i]["CharClass"].ToString();
            //        FGrdSpecification[i + 1, 3] = DS.Tables[0].Rows[i]["Specification"].ToString();
            //        FGrdSpecification[i + 1, 4] = DS.Tables[0].Rows[i]["LowerLimit"].ToString();
            //        FGrdSpecification[i + 1, 5] = DS.Tables[0].Rows[i]["UpperLimit"].ToString();
            //        FGrdSpecification[i + 1, 6] = DS.Tables[0].Rows[i]["MeasurementTech"].ToString();
            //        FGrdSpecification[i + 1, 7] = DS.Tables[0].Rows[i]["SampleSize"].ToString();



            //    }
            //}

            FGrdSpecification.Visible = false;
            InnerPanel.Visible = false;
            groupBox1.Visible = true;
            FGrdPLCP.Visible = true;
            tabControl1.Visible = true;
            FGrdCoreTeam.Visible = true;
            FGrdPLCP.Visible = true;


        }

        private void InnerDataDel(DataTable DT2)
        {
            try
            {
                int CurrentRow = FGrdPLCP.RowSel;
                string PCPLNo = Convert.ToString(TxtLocationCode.Text + TxtPlanNo.Text + "/" + TxtAccYeary.Text);

                int j = 0;
                j = DT2.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        string InnerPartNo = TxtPartNo.Text;
                        string InnerPartName = TxtPartName.Text;
                        string InnerProcessNo = TxtInnerProcessCode.Text;
                        string InnerProcessName = Convert.ToString(FGrdPLCP[CurrentRow, 2]);

                        //if ((DtData2.Rows[j - 1]["PCPLNo"].ToString() == PCPLNo) && (DtData2.Rows[j - 1]["InnerProcessNo"].ToString() == InnerProcessNo) & (DtData2.Rows[j - 1]["InnerPartNo"].ToString() == InnerPartNo))
                        if ((DtData2.Rows[j - 1]["PCPLNo"].ToString() == PCPLNo) & (DtData2.Rows[j - 1]["InnrProcessCode"].ToString() == TxtInnerProcessCode.Text))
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


        private void button1_Click(object sender, EventArgs e)
        {
            try
            {
                FGrdSpecification.Rows.Count = 1;
                FGrdSpecification.Rows.Count = 2;
                FGrdPLCP.Visible = true;
                InnerPanel.Visible = false;


                BtnSubmit.Visible = true;
                BtnCancel.Visible = true;
                tabControl1.Visible = true;
                FGrdSpecification.Visible = false;


            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            FillGrid("FillGrid");
            SW.SWRowHeaderNoComp(FlexEditPLCP);
            TxtSEnquiryNo.Clear();
            TxtSCustCode.Clear();
            //DTP4.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            SFill();
            SW.SWRowHeaderNoComp(FlexEditPLCP);
        }

        private void TbPLCP_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbPLCP.SelectedTab.Text == "Edit")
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

        private void DTPCustQC_ValueChanged(object sender, EventArgs e)
        {
            TxtCustQCDate.Text = Convert.ToDateTime((DTPCustQC.Text)).ToString("dd/MM/yyyy");
        }

        private void DTPSuppApp_ValueChanged(object sender, EventArgs e)
        {
            TxtCustSupPlanDate.Text = Convert.ToDateTime((DTPSuppApp.Text)).ToString("dd/MM/yyyy");
        }

        private void DTPDueDate_ValueChanged(object sender, EventArgs e)
        {
            TxtDueDate.Text = Convert.ToDateTime((DTPDueDate.Text)).ToString("dd/MM/yyyy");
        }

        private void DTPOtherAppDate_ValueChanged(object sender, EventArgs e)
        {
            TxtOtherAppDate.Text = Convert.ToDateTime((DTPOtherAppDate.Text)).ToString("dd/MM/yyyy");
        }

        private void TxtInnPartNo_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtInnPartNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Part1");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PLCP");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInnerProcessCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Process");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PLCP");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInnerProcessCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Process");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PLCP");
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

        private void TxtInnPartNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Part1");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PLCP");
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
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PLCP");
                        FrmV.Show(this);
                    }
                }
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
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PLCP");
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
                        Callsearch("PLCP");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PLCP");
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
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PLCP");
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
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PLCP");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FGrdPLCP_KeyDown(object sender, KeyEventArgs e)
        {
            int selectedRow = FGrdPLCP.Row;

            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
            }
            if (e.KeyCode == Keys.F1)
            {
                if (FGrdPLCP.ColSel == 1)
                {
                    Callsearch("PLCP");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PLCP");
                    FrmV.Show(this);
               }
                    
           }

            if (e.KeyCode == Keys.F2)
            {
                if (FGrdPLCP.Rows.Count > 1)
                {
                    SW.C1RowDelete(FGrdPLCP);
                    SW.SWRowHeaderNocomp(FGrdPLCP);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(FGrdPLCP);
                SW.SWRowHeaderNocomp(FGrdPLCP);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FGrdPLCP, FGrdPLCP.Cols.Count, 13);
                SW.SWRowHeaderNocomp(FGrdPLCP);
            }
        }

        private void FGrdCoreTeam_KeyDown(object sender, KeyEventArgs e)
        {
            int selectedRow = FGrdCoreTeam.Row;

            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
            }
            if (e.KeyCode == Keys.F1)
            {
                if (FGrdCoreTeam.ColSel == 1)
                {
                    Callsearch("Employee");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PLCP");
                    FrmV.Show(this);
                    
                }
            }
      
            if (e.KeyCode == Keys.F2)
            {
                if (FGrdCoreTeam.Rows.Count > 1)
                {
                    SW.C1RowDelete(FGrdCoreTeam);
                    SW.SWRowHeaderNocomp(FGrdCoreTeam);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(FGrdCoreTeam);
                SW.SWRowHeaderNocomp(FGrdCoreTeam);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FGrdCoreTeam, FGrdCoreTeam.Cols.Count, 13);
                SW.SWRowHeaderNocomp(FGrdCoreTeam);
            }
        }

        private void FGrdSpecification_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (FGrdSpecification.Rows.Count > 1)
                {
                    SW.C1RowDelete(FGrdSpecification);
                    SW.SWRowHeaderNocomp(FGrdSpecification);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(FGrdSpecification);
                SW.SWRowHeaderNocomp(FGrdSpecification);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FGrdSpecification, FGrdSpecification.Cols.Count, 13);
                SW.SWRowHeaderNocomp(FGrdSpecification);
            }
        }

        private void TxtCheckedName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("CheckedBy");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PLCP");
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

                    Callsearch("CheckedBy");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PLCP");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FGrdCoreTeam_DoubleClick(object sender, EventArgs e)
        {
            int selectedRow = FGrdCoreTeam.Row;
            //int CurrentRow = FlexGrdAAPQP.Row;

            if (FGrdCoreTeam.ColSel == 1)
            {
                //FGrdCoreTeam.Cols[3].AllowEditing = false;
                Callsearch("Employee");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PLCP");
                FrmV.Show(this);
            }
        }

        private void BtnOk1_Click(object sender, EventArgs e)
        {
            InnerDataDel(DtData2);
            for (int i = 0; i < FGrdSpecification.Rows.Count - 1; i++)
            {
                string com = TxtLocationCode.Text + TxtPlanNo.Text + "/" + TxtAccYeary.Text;
                DRow2 = DtData2.NewRow();
                //DtData1.Rows.Clear();
                int CurrentRow = FGrdSpecification.RowSel;
                DRow2["PCPLNo"] = Convert.ToString(com);
                //DRow2["ProcessNo"] = Convert.ToString(FGrdPLCP[CurrentRow, 1]);
                //DRow2["ProcessName"] = Convert.ToString(FGrdPLCP[CurrentRow, 2]);
                DRow2["Product"] = Convert.ToString(FGrdSpecification[i + 1, 1]);
                DRow2["Process"] = Convert.ToString(FGrdSpecification[i + 1, 2]);
                DRow2["CharClass"] = Convert.ToString(FGrdSpecification[i + 1, 3]);
                DRow2["Specification"] = Convert.ToString(FGrdSpecification[i + 1, 4]);
                DRow2["TMinSign"] = Convert.ToString(FGrdSpecification[i + 1, 6]);
                DRow2["LowerLimit"] = Convert.ToString(FGrdSpecification[i + 1, 9]);
                DRow2["TMaxSign"] = Convert.ToString(FGrdSpecification[i + 1, 10]);
                DRow2["UpperLimit"] = Convert.ToString(FGrdSpecification[i + 1, 11]);
                DRow2["MeasurementTech"] = Convert.ToString(FGrdSpecification[i + 1, 12]);
                DRow2["SampleSize"] = Convert.ToString(FGrdSpecification[i + 1, 18]);
                DRow2["SampleFrequency"] = Convert.ToString(FGrdSpecification[i + 1, 19]);
                DRow2["SampleCntrlMethod"] = Convert.ToString(FGrdSpecification[i + 1, 20]);
                DRow2["SampleReacPlan"] = Convert.ToString(FGrdSpecification[i + 1, 21]);
                DRow2["CorrectiveAction"] = Convert.ToString(FGrdSpecification[i + 1, 22]);
                DtData2.Rows.Add(DRow2);
                DtAllocate2 = DtData2;

            }

            //int selectedRow = FGrdSpecification.Row;
            //DataSet DS = new DataSet();
            //DataTable DtData2 = new DataTable();
            //DataTable DtAllocate2 = new DataTable();
            //DataRow DRow2 = null;
            //string com = TxtLocationCode.Text + TxtPlanNo.Text + '/' + TxtAccYear.Text;
            //DS = BL.SelectPLCP("", "SelectDt1");
            //int row = DS.Tables[0].Rows.Count;
            //if (row > 0)
            //{
            //    FGrdSpecification.Rows.Add();
            //    for (int i = 0; i < row; i++)
            //    {
            //        FGrdSpecification.Rows.Add();
            //        FGrdSpecification[i + 1, 1] = DS.Tables[0].Rows[i]["Product"].ToString();
            //        FGrdSpecification[i + 1, 2] = DS.Tables[0].Rows[i]["CharClass"].ToString();
            //        FGrdSpecification[i + 1, 3] = DS.Tables[0].Rows[i]["Specification"].ToString();
            //        FGrdSpecification[i + 1, 4] = DS.Tables[0].Rows[i]["LowerLimit"].ToString();
            //        FGrdSpecification[i + 1, 5] = DS.Tables[0].Rows[i]["UpperLimit"].ToString();
            //        FGrdSpecification[i + 1, 6] = DS.Tables[0].Rows[i]["MeasurementTech"].ToString();
            //        FGrdSpecification[i + 1, 7] = DS.Tables[0].Rows[i]["SampleSize"].ToString();



            //    }
            //}

            FGrdSpecification.Visible = false;
            InnerPanel.Visible = false;
            groupBox1.Visible = true;
            FGrdPLCP.Visible = true;
            tabControl1.Visible = true;
            FGrdCoreTeam.Visible = true;
            FGrdPLCP.Visible = true;

        }

        private void BtnCancel1_Click(object sender, EventArgs e)
        {
            try
            {
                FGrdSpecification.Rows.Count = 1;
                FGrdSpecification.Rows.Count = 2;
                FGrdPLCP.Visible = true;
                InnerPanel.Visible = false;
                CmbStatus.Text = "No";

                BtnSubmit.Visible = true;
                BtnCancel.Visible = true;
                tabControl1.Visible = true;
                FGrdSpecification.Visible = false;


            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FGrdPLCP_DoubleClick(object sender, EventArgs e)
        {
           // int selectedRow = FGrdPLCP.Row;
           // //int CurrentRow = FlexGrdAAPQP.Row;

           // if (FGrdPLCP.ColSel == 1)
           // {
           //     Callsearch("PLCP");
           //     SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PLCP");
           //     FrmV.Show(this);
           //}
        }

        private void FGrdSpecification_KeyDown_1(object sender, KeyEventArgs e)
        {

            if (e.KeyCode == Keys.F2)
            {
                if (FGrdSpecification.Rows.Count > 1)
                {
                    SW.C1RowDelete(FGrdSpecification);
                    SW.SWRowHeaderNocomp(FGrdSpecification);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(FGrdSpecification);
                SW.SWRowHeaderNocomp(FGrdSpecification);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FGrdSpecification, FGrdSpecification.Cols.Count, 13);
                SW.SWRowHeaderNocomp(FGrdSpecification);
            }
        }

        private void TxtContactPerson_KeyDown(object sender, KeyEventArgs e)
        {
           
        }

        private void TxtContactPerson_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.KeyChar = Char.ToUpper(e.KeyChar);
            SW.SpaceValidate(TxtContactPerson, e);
            SW.charValidate(TxtContactPerson, e);
        }

        private void CmbStatus_BackColorChanged(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Update")
            {
                if (CmbStatus.Text == "Yes")
                {
                    CmbStatus.BackColor = Color.Green;
                    CmbStatus.SelectedItem = false;
                }
                
                else if (CmbStatus.Text == "No")
                {
                    CmbStatus.BackColor = Color.Red;
                }
            }
        }

        private void CmbStatus_Leave(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Update")
            {
                if (CmbStatus.Text == "Yes")
                {
                    CmbStatus.BackColor = Color.Green;
                    CmbStatus.SelectedItem = false;
                }
               
                else if (CmbStatus.Text == "No")
                {
                    CmbStatus.BackColor = Color.Red;
                }
            }
        }

        private void CmbStatus_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Update")
            {
                if (CmbStatus.Text == "Yes")
                {
                    CmbStatus.BackColor = Color.Green;
                    CmbStatus.SelectedItem = false;
                }

                else if (CmbStatus.Text == "No")
                {
                    CmbStatus.BackColor = Color.Red;
                }
            }
        }

        private void CmbStatus_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtSuppCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SupplierCode");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PLCP");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSuppCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    TxtLocationCode.ReadOnly = true;
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("SupplierCode");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PLCP");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSuppCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SupplierCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PLCP");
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

        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {
        //    try
        //    {
        //        if (tabControl1.SelectedTab.Text == "Plant")
        //        {
        //            //SW.SWCntrlsClear(this);
        //            FGrdPLCP.Rows.Count = 1;
        //            FGrdPLCP.Rows.Count = 2;
        //            FGrdCoreTeam.Rows.Count = 1;
        //            FGrdCoreTeam.Rows.Count = 2;
        //        }
        //        else
        //        {
        //            FGrdPLCP.Rows.Count = 1;
        //            FGrdPLCP.Rows.Count = 2;
        //            FGrdCoreTeam.Rows.Count = 1;
        //            FGrdCoreTeam.Rows.Count = 2;
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //    SW.SWRowHeaderNoComp(FlexEditPLCP);
        }

        private void TxtCustQCDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        e.Handled = true;
                        SW.SWDate(keyascii, TxtCustQCDate);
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
                MessageBox.Show(ex.Message.ToString());
            }


        }

        private void TxtCustSupPlanDate_KeyPress(object sender, KeyPressEventArgs e)
        {

            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        e.Handled = true;
                        SW.SWDate(keyascii, TxtCustSupPlanDate);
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
                MessageBox.Show(ex.Message.ToString());
            }

           

        }

        private void TxtDueDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        e.Handled = true;
                        SW.SWDate(keyascii, TxtDueDate);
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
                MessageBox.Show(ex.Message.ToString());
            }


        }

        private void TxtOtherAppDate_KeyPress(object sender, KeyPressEventArgs e)
        {

            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        e.Handled = true;
                        SW.SWDate(keyascii, TxtOtherAppDate);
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
                MessageBox.Show(ex.Message.ToString());
            }


        }

        private void Add_Click(object sender, EventArgs e)
        {

        }

        private void ChkRev_CheckedChanged(object sender, EventArgs e)
        {
            
            if (ChkRev.Checked == true)
            {
                //CodeGen();
                LblRevNo.Visible = true;
                txtCustRev.Visible = true;
                LblRevDate.Visible = true;
                txtRevDt.Visible = true;
                textBox3.Visible = true;
                LblRevRec.Visible = true;
                LblS3.Visible = true;

                DTP1.Visible = true;
                txtRevDt.Visible = true;
                int count = 0;
                SqlConnection con;
                con = SW.SwotConnection();
                con.Open();
                string com = TxtLocationCode.Text + TxtPlanNo.Text + '/' + TxtAccYeary.Text;
                SqlCommand cmd = new SqlCommand("Select Max(RevNo) as 'RevNo' From Tbl_NPDPCPLHd Where PCPLNo='" + com + "'", con);
                SqlDataReader dr;
                dr = cmd.ExecuteReader();

                while (dr.Read())
                {
                    if (dr["RevNo"] == DBNull.Value)
                    {
                        count = 1;
                    }
                    else
                    {
                        count = Convert.ToInt32(dr["RevNo"].ToString());
                        count += 1;
                    }
                }
                txtCustRev.Text = count.ToString();
                dr.Close();
                con.Close();
                txtRevDt.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
            }

            else
            {
                LblRevNo.Visible = false;
                txtCustRev.Visible = false;
                LblRevDate.Visible = false;
                txtRevDt.Visible = false;
                DTP1.Visible = false;
                txtRevDt.Visible = false;
                textBox3.Visible = false;
                LblRevRec.Visible = false;
                LblS3.Visible = false;
            }
        }
    }
    
}