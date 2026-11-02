using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Data.SqlClient;
using System.Windows.Forms;

namespace SWOT_MFG
{
    public partial class FrmSupSch : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        String Data = "0";
        Blayer BL = new Blayer();
        String StrAction;
        int _intIncNo;
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;
        DataTable PageDt = new DataTable();
        DataTable DtData = new DataTable();
        DataTable DtData1 = new DataTable();
        DataRow DRow1;
        DataTable DtAllocate = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        int app = 0;
        int Month;

        public FrmSupSch()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            int CurrentRow = FlexGridSupSch.Row;
            FlexGridSupSch[CurrentRow, 6] = "Click";
           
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

        public FrmSupSch(string ScheduleNo = "")
         {
             
            InitializeComponent();
            lblApprovalStatus.Visible = false;
            cmbApprovalStatus.Visible = false;
            CmbStatus.Text = "Pending";
            DtData1.Columns.Add(new DataColumn("ScheduleNo", typeof(string)));
            DtData1.Columns.Add(new DataColumn("PoNo", typeof(string)));
            DtData1.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DtData1.Columns.Add(new DataColumn("ScheduleDate", typeof(string)));
            DtData1.Columns.Add(new DataColumn("ScheduleQty", typeof(double)));
            DtData1.Columns.Add(new DataColumn("RowNo", typeof(int)));
            DtData1.Columns.Add(new DataColumn("SINO", typeof(int)));
            if (!String.IsNullOrEmpty(ScheduleNo))
            {
                TbCtrlSupplierSchedule.TabPages.Remove(Edit);
                //label49.Visible = true;
                //CmbStatus.Visible = true;
                BtnSubmit.Text = "&Approve";
                StrAction = "Approve";
                
                DisplayHeaderTable(ScheduleNo);
                string sp = (Convert.ToString(ScheduleNo));
                string[] sps;
                sps = sp.Split("/".ToCharArray());
                app = 1;
                TxtSchNo.Text = sps[0].Substring(Convert.ToInt32(TxtLocationCode.Text.Length));
                TxtSchAcc.Text = sps[1];
                DisplayDtTable(ScheduleNo);
                DisplayInner("SelectInner", ScheduleNo);
                FlexGridSupSch.Enabled = false;
                TxtLocationCode.ReadOnly = true;
                TxtSupCode.ReadOnly = true;
                TxtPONo.ReadOnly = true;
                TxtRemarks.ReadOnly = true;              
                Cmbmonth.Enabled = false;
                TxtYr.Enabled = false;
                FlexGridSupSch.Enabled = false;
                
                if (BtnSubmit.Text == "&Update")
                {
                    if (CmbStatus.Text == "Approved")
                    {
                        CmbStatus.BackColor = Color.Green;
                        CmbStatus.SelectedItem = false;
                    }
                    else if (CmbStatus.Text == "Not Approved")
                    {
                        CmbStatus.BackColor = Color.OrangeRed;
                    }
                    else if (CmbStatus.Text == "Pending")
                    {
                        CmbStatus.BackColor = Color.Red;
                    }
                }
               Data = "1";
               lblApprovalStatus.Visible = true;
               cmbApprovalStatus.Visible = true;
            }
         }
        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit" && !string.IsNullOrEmpty(TxtLocationCode.Text))
            {
                _intIncNo = SW.SWGetMaxCode("Tbl_SupplierScheduleHd", "IncNo", "LocationCode", "AccountYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                TxtSchNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                TxtSupCode.Focus();


            }
        }

        public void Callsearch(string _strOpt)
        {

            switch (_strOpt)
            {
               
                case "Supplier":
                    SW.SWComSearch("PurchaseCallSearch", "SUPSCHSUPPLIER", "Supplier", TxtLocationCode.Text, "", "", "", "", "", "", "", "");


                    break;
                case "PONO":
                    SW.SWComSearch("PurchaseCallSearch", "SUPSCHPONO", "PONO", TxtSupCode.Text, TxtLocationCode.Text, "", "", "", "", "", "", "");


                    break;
                case "PONOItem":
                    SW.SWComSearch("PurchaseCallSearch", "PoItem", "PONOItem", TxtSupCode.Text, TxtLocationCode.Text, TxtPONo.Text, "", "", "", "", "", "");


                    break;
                case "Location":

                    SW.SWComSearch("PurchaseCallSearch", "SUPSCHLOCATION", "Location",MdlAuto.StrUserName, "", "", "", "", "", "", "", "");

                    break;

                case "SSupSch":

                    SW.SWComSearch("PurchaseCallSearch", "SUPSCHSUPSCH", "SSupSch", MdlAuto.StrAccYear, TxtSLocationCode.Text, TxtFrom.Text, TxtTo.Text, TxtItemCode.Text, TextSupCode.Text, TxtScheduleMonth.Text, "", "");
                    break;

                case "Slocation":

                    SW.SWComSearch("PurchaseCallSearch", "SUPSCHSLOCATION", "Slocation", MdlAuto.StrAccYear, TxtSSchNo.Text, TxtFrom.Text, TxtTo.Text,TxtItemCode.Text,TextSupCode.Text,TxtScheduleMonth.Text, "", "");
                    break;

                case "ItemSN" :
                    SW.SWComSearch("PurchaseCallSearch", "SUPNITEMCODE", "ItemSN", MdlAuto.StrAccYear, TextSupCode.Text, TxtFrom.Text, TxtTo.Text, TxtSLocationCode.Text, TxtSSchNo.Text, TxtScheduleMonth.Text, "", "");
                    break;

                case "Ssupcod" :
                    SW.SWComSearch("PurchaseCallSearch", "SSNSUPCODE", "Ssupcod", MdlAuto.StrAccYear, TxtItemCode.Text, TxtFrom.Text, TxtTo.Text, TxtSLocationCode.Text, TxtSSchNo.Text, TxtScheduleMonth.Text, "", "");
                    break;
                case "SCheduleMonth":
                    SW.SWComSearch("PurchaseCallSearch", "SScheduleMonth", "SCheduleMonth", MdlAuto.StrAccYear, TxtItemCode.Text, TxtFrom.Text, TxtTo.Text, TxtSLocationCode.Text, TxtSSchNo.Text, "", "", "");
                    break;

                }

        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {

            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "SSupSch":
                    TxtSSchNo.Text = FrmViewNew.listvar;
                    TxtSSchNo.ForeColor = Color.Black;
                    break;
                case "SCheduleMonth":
                    TxtScheduleMonth.Text = FrmViewNew.listvar;
                    //TxtSSchNo.ForeColor = Color.Black;
                    break;
                    

                case "Supplier":
                    TxtSupCode.Text = FrmViewNew.listvar;
                    TxtSupName.Text = FrmViewNew.ListSubVar;
                    TxtPONo.Focus();
                    break;

                case "PONO":

                    TxtPONo.Text = FrmViewNew.listvar;
                    TxtPODt.Text = Convert.ToDateTime(FrmViewNew.ListSubVar).ToString("dd/MM/yyyy");
                    TxtYr.Text = Convert.ToString(DateTime.Now.Year);
                    TxtYr.ReadOnly = false;
                    TxtPlaceofDespatchcode.Text = SW.SWGet_Name("PlaceofDispatch", "tbl_posupplierhd", "PoNo", TxtPONo.Text);
                    TxtPlaceofDespatchname.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtPlaceofDespatchcode.Text);
                //    DTPDUE.Text = SW.SWGet_Name("DueDate", "ViwSupPoAmd", "PoNo", FrmViewNew.listvar);
                    DTPDUE.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    DataSet dt = new DataSet();
                       dt = BL.Purchasesettingscreenselectdt("SelectSuppAuto", "");
                int row1 = dt.Tables[0].Rows.Count;
                if (row1 > 0)
                {
                    if (Convert.ToInt32(dt.Tables[0].Rows[0]["SupplieritemAuto"]) == 1)
                    {

                        DataTable DT = new DataTable();
                        DT = BL.SupSchselect("POViw", FrmViewNew.listvar, TxtLocationCode.Text, "", "", "", "", TxtSupCode.Text, "", "");
                        FlexGridSupSch.Rows.Count = 1;
                        int row = DT.Rows.Count;
                        if (row > 0)
                        {
                            for (int i = 0; i < row; i++)
                            {
                                FlexGridSupSch.Rows.Add();
                                FlexGridSupSch[i + 1, 1] = DT.Rows[i]["ItemCode"].ToString();
                                FlexGridSupSch[i + 1, 2] = DT.Rows[i]["ItemName"].ToString();
                                FlexGridSupSch[i + 1, 3] = DT.Rows[i]["CustomerPartNo"].ToString();
                                FlexGridSupSch[i + 1, 4] = DT.Rows[i]["Qty"].ToString();
                                FlexGridSupSch[i + 1, 6] = "Click";
                                FlexGridSupSch[i + 1, 7] = DT.Rows[i]["UOM"].ToString();
                               
                            }
                        }

                        else
                        {
                            FlexGridSupSch.Rows.Count = 2;
                        }
                    }
                }
                    SW.SWRowHeaderNoComp(FlexGridSupSch);
                    Cmbmonth.Focus();
                    for (int i = 1; i < FlexGridSupSch.Rows.Count; i++)
                    {
                        CalculateAmount(i);
                    }

                    break;

                case "PONOItem": 
                    
                    //DataTable DT = BL.SupSchselect("PODt", FrmViewNew.listvar, "", "", "", "", "", "");
                    //FlexGridSupSch.Rows.Count = 1;
                    //if (DT.Rows.Count > 0)
                    //{
                    //    for (int i = 0; i < DT.Rows.Count; i++)
                    //    {
                    //        FlexGridSupSch.Rows.Add();

                    //        FlexGridSupSch[i + 1, 1] = DT.Rows[i]["ItemCode"].ToString();
                    //        FlexGridSupSch[i + 1, 2] = DT.Rows[i]["ItemName"].ToString();
                    //        FlexGridSupSch[i + 1, 3] = DT.Rows[i]["Qty"].ToString();
                    //        FlexGridSupSch[i + 1, 6] = DT.Rows[i]["UOM"].ToString();
                    //        FlexGridSupSch[i + 1, 5] = "Click";
                    //        FlexGridSupSch[i + 1, 4] = "";

                    //    }
                    //}
                    //TxtYr.Text = Convert.ToString(DateTime.Now.Year);
                    //SW.SWRowHeaderNoComp(FlexGridSupSch);
                    //Cmbmonth.Focus();
                    //FlexGridSupSch.Col = 4;

                    int RowCount = FlexGridSupSch.Rows.Count;
                    if ((FlexGridSupSch.Row + 1) == RowCount)
                    {
                        if (SW.SWFlexGridCheckReaptedTwo(FlexGridSupSch, FrmViewNew.listvar, FrmViewNew.ListSubVar, 1, 2))
                        {
                            RowCount = FlexGridSupSch.Rows.Count;
                            FlexGridSupSch[RowCount - 1, 1] = FrmViewNew.listvar;
                            FlexGridSupSch[RowCount - 1, 2] = FrmViewNew.ListSubVar;
                            FlexGridSupSch[RowCount - 1, 3] = FrmViewNew.ListSubVar1;
                            //FlexGridSupSch[RowCount - 1, 4] = FrmViewNew.ListSubVar;
                            //FlexGridSupSch[RowCount - 1, 5] = FrmViewNew.ListSubVar1;
                            FlexGridSupSch[RowCount - 1, 4] = FrmViewNew.ListSubVar2;
                            FlexGridSupSch[RowCount - 1, 7] = FrmViewNew.ListSubVar3;                                                
                           
                        }

                        else
                        {
                            MessageBox.Show("This Itemcode Already Exist", SW.strCompanyName);
                        }
                        SW.SWRowHeaderNocomp(FlexGridSupSch);
                    }
                    else
                    {
                        int selectedRow = FlexGridSupSch.Row;
                        if (SW.SWFlexGridCheckReaptedTwo(FlexGridSupSch, FrmViewNew.listvar, FrmViewNew.ListSubVar, 1, 2))
                        {

                            FlexGridSupSch[selectedRow, 1] = FrmViewNew.listvar;
                            FlexGridSupSch[selectedRow, 2] = FrmViewNew.ListSubVar;
                            FlexGridSupSch[selectedRow, 3] = FrmViewNew.ListSubVar1;
                            FlexGridSupSch[selectedRow, 4] = FrmViewNew.ListSubVar2;
                            FlexGridSupSch[selectedRow, 7] = FrmViewNew.ListSubVar3;                       
                         }
                        else
                        {
                            MessageBox.Show("This Itemcode Already Exist", SW.strCompanyName);
                        }
                        SW.SWRowHeaderNocomp(FlexGridSupSch);
                    }
                    
                    break;



                case "Location":
                    TxtLocationCode.Text = FrmViewNew.listvar;
                    TxtLocationName.Text = FrmViewNew.ListSubVar;
                    TxtSchDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    DTPDUE.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    TxtSchAcc.Text = Convert.ToString(SW.STGenAccYear().ToString());
                    TxtSupCode.Focus();
                    break;

                case "Slocation":

                    TxtSLocationCode.Text = FrmViewNew.listvar;
                    TxtSLocationName.Text = FrmViewNew.ListSubVar;
                    TxtSLocationName.ForeColor = Color.Black;
                    break;


                case "ItemSN" :
                    TxtItemCode.Text = FrmViewNew.listvar;
                    TxtItemName.Text = FrmViewNew.ListSubVar;
                    break;

                case "Ssupcod" :
                    TextSupCode.Text = FrmViewNew.listvar;
                    break;
            }

        }

        //public void Amount()
        //{
        //    for (int i = 1; i < FlexGridSupSch.Rows.Count; i++)   // FlexGrid starts from 1
        //    {
        //        if (FlexGridSupSch[i, 1] != null && FlexGridSupSch[i, 5] != null)
        //        {
        //            double Rate = Convert.ToDouble(
        //                SW.SWGet_NameTwo("Rate", "tbl_posupplierdt",
        //                "PoNO", TxtPONo.Text,
        //                "Itemcode", Convert.ToString(FlexGridSupSch[i, 1]))
        //            );

        //            double ScheduleQty = Convert.ToDouble(FlexGridSupSch[i, 5]);

        //            double Amount = ScheduleQty * Rate;

        //            FlexGridSupSch[i, 9] = Amount;
        //        }
        //    }
        //}


        public void DisplayDtTable(string SchNo)
        {

            DataTable DT = BL.SupSchselect("SelectDt", SchNo,"","","","","", "","","");
            FlexGridSupSch.Rows.Count = 1;
            if (DT.Rows.Count > 0)
            {
                for (int i = 0; i < DT.Rows.Count; i++)
                {
                    FlexGridSupSch.Rows.Add();
                    FlexGridSupSch[i + 1, 1] = DT.Rows[i]["ItemCode"].ToString();
                    FlexGridSupSch[i + 1, 2] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DT.Rows[i]["ItemCode"].ToString());
                    //FlexGridSupSch[i + 1, 3] = DT.Rows[i]["CustomerPartNo"].ToString();
                    if (Convert.ToString(DT.Rows[i]["CustomerPartNo"]) == "" || Convert.ToString(DT.Rows[i]["CustomerPartNo"]) == null)
                    {
                        FlexGridSupSch[i + 1, 3] = SW.SWGet_Name("CustomerpartNo", "Tbl_ItemHd", "ItemCode", DT.Rows[i]["ItemCode"].ToString());
                    }
                    else
                    {
                        FlexGridSupSch[i + 1, 3] = DT.Rows[i]["CustomerPartNo"].ToString();
                    }
                    FlexGridSupSch[i + 1, 4] = DT.Rows[i]["POQty"].ToString();
                    FlexGridSupSch[i + 1, 5] = DT.Rows[i]["ScheduleQty"].ToString();
                    FlexGridSupSch[i + 1, 7] = DT.Rows[i]["UOM"].ToString();
                    FlexGridSupSch[i + 1, 8] = DT.Rows[i]["Remarks"].ToString();
                    FlexGridSupSch[i + 1, 9] = DT.Rows[i]["Amount"].ToString();
                    FlexGridSupSch[i + 1, 10] = DT.Rows[i]["PerRate"].ToString();
                    FlexGridSupSch[i + 1, 6] = "Click";


                }
            }
           

            SW.SWRowHeaderNoComp(FlexGridSupSch);

        }
        public void call()
        {
            StrAction = "Approve";
            BtnSubmit.Text = "&Approve";
        }
        public void DisplayHeaderTable(string SchNo)
        {
            DataTable DT = BL.SupSchselect("SelectHd", SchNo,"","","","","",MdlAuto.StrAccYear,"","");
            if (DT.Rows.Count > 0)
            {
                if (Convert.ToString(DT.Rows[0]["ScheduleDate"]) == "")
                {
                    TxtSchDt.Text = "";
                }
                else
                {
                    TxtSchDt.Text = Convert.ToDateTime(DT.Rows[0]["ScheduleDate"]).ToString("dd/MM/yyyy");
                }
                if (Convert.ToString(DT.Rows[0]["DueDate"]) == "")
                {
                    DTPDUE.Text = "";
                }
                else
                {
                    DTPDUE.Text = Convert.ToDateTime(DT.Rows[0]["DueDate"]).ToString("dd/MM/yyyy");
                }
                TxtSupCode.Text = DT.Rows[0]["SupplierCode"].ToString();
                TxtSupName.Text = SW.SWGet_Name("PartyName", "Tbl_VendorHd", "PartyCode", DT.Rows[0]["SupplierCode"].ToString());
                TxtPONo.Text = DT.Rows[0]["PONO"].ToString();
                TxtPODt.Text = (Convert.ToDateTime(SW.SWGet_Name("PoDate", "Tbl_POSupplierHd", "PoNo", DT.Rows[0]["PONO"].ToString())).ToString("dd/MM/yyyy"));
                TxtYr.Text = DT.Rows[0]["ScheduleYear"].ToString();
                Cmbmonth.Text = SW.ComboboxEdit( DT.Rows[0]["ScheduleMonth"].ToString());                
                TxtRemarks.Text = DT.Rows[0]["Remarks"].ToString();
                TxtLocationCode.Text = SW.SWGet_NameTwo("LocationCode", "Tbl_SupplierScheduleHd", "PONO", DT.Rows[0]["PONO"].ToString(), "SupplierCode", DT.Rows[0]["SupplierCode"].ToString());

                if (Convert.ToString(DT.Rows[0]["EffictivefromDate"]) == "")
                {
                    DTPFrom.Text = "";
                }
                else
                {
                    DTPFrom.Text = Convert.ToDateTime(DT.Rows[0]["EffictivefromDate"]).ToString("dd/MM/yyyy");
                }
                if (Convert.ToString(DT.Rows[0]["EffictiveToDate"]) == "")
                {
                    DTPTo.Text = "";
                }
                else
                {
                    DTPTo.Text = Convert.ToDateTime(DT.Rows[0]["EffictiveToDate"]).ToString("dd/MM/yyyy");
                }

                CmbStatus.Text = DT.Rows[0]["Approval"].ToString();
                SchQty.Text = DT.Rows[0]["TotSchQty"].ToString();
                TxtPlaceofDespatchcode.Text = SW.SWGet_Name("PlaceofDispatch", "tbl_posupplierhd", "PoNo", TxtPONo.Text);
                TxtPlaceofDespatchname.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtPlaceofDespatchcode.Text);
            }

        }

        public void ChangeRecord(String StrAction)
        {

            String FlagType = "";
            if (StrAction == "Save")
            {
                FlagType = "Insert";
                InsertTable(FlagType);
            }
            else if (StrAction == "Update")
            {
                FlagType = "Update";
                InsertTable(FlagType);
            }
            else if (StrAction == "Approve")
            {
                FlagType = "Approve";
                InsertTable1(FlagType);
            }


        }
        private void InsertTable1(string FlagType)
        {
            String Approval = SW.SWGet_Name("DocNo", "ViwApprovalCount", "DocNo", "1116");
             if (Approval != "")
             {
                 if (StrAction == "Save")
                 {
                     CodeGen();
                 }


                 DataTable DtInsert1 = new DataTable();
                 DataTable DtData1 = new DataTable();
                 DataTable DtAllocate1 = new DataTable();
                 string com1 = TxtLocationCode.Text + TxtSchNo.Text + '/' + TxtSchAcc.Text;

                 DataRow DRow1 = null;
                 DtData1.Columns.Add(new DataColumn("docType", typeof(string)));
                 DtData1.Columns.Add(new DataColumn("docNo", typeof(string)));
                 DtData1.Columns.Add(new DataColumn("docValue", typeof(string)));
                 DtData1.Columns.Add(new DataColumn("reqDateTime", typeof(string)));
                 DtData1.Columns.Add(new DataColumn("remarks", typeof(string)));
                 DtData1.Columns.Add(new DataColumn("isApproved", typeof(string)));
                 DtData1.Columns.Add(new DataColumn("apprDateTime", typeof(string)));
                 DtData1.Columns.Add(new DataColumn("markAsNextLevelApproval", typeof(string)));
                 DtData1.Columns.Add(new DataColumn("ID", typeof(int)));
                 DtData1.Columns.Add(new DataColumn("CC", typeof(string)));
                 DtData1.Columns.Add(new DataColumn("C011_ID", typeof(int)));
                 // FlexGridPurIndNote.Rows.Count = 1;
                 //for (int i = 0; i < FlexGrdMonthSch.Rows.Count - 1; i++)
                 //{
                 String ChkApproved;
                 if (cmbApprovalStatus.SelectedValue.ToString() == "1202")
                 {
                     ChkApproved = "Y";
                 }
                 else
                 {
                     ChkApproved = "N";
                 }
                 if (cmbApprovalStatus.SelectedValue.ToString() == "1203")
                 {
                     ChkApproved = "R";
                 }
                 DRow1 = DtData1.NewRow();
                 DRow1["docType"] = "1116";
                 DRow1["docNo"] = com1.ToString();
                 DRow1["docValue"] = SchQty.Text;
                 DRow1["reqDateTime"] = "";
                 DRow1["remarks"] = "";
                 DRow1["isApproved"] = ChkApproved;
                 DRow1["apprDateTime"] = "";
                 DRow1["markAsNextLevelApproval"] = "";
                 string apprNotificationIDVal = SW.SWGet_NameFour("ID", "ApporvalNotifications", "docNo", com1.ToString(), "isApproved", "N", "apprEmpID", MdlAuto.StrLoginEmployeeCode, "docType", "1116");
                 DRow1["ID"] = apprNotificationIDVal;
                 DRow1["CC"] = "";
                 // 1108 - as Supplier PO in C011 Param Details Table
                 DRow1["C011_ID"] = "1116";
                 DtData1.Rows.Add(DRow1);
                 DtAllocate1 = DtData1;

                 //}
                 DtInsert1 = BL.DocApproval(DtAllocate1, FlagType, MdlAuto.StrLoginEmployeeCode);
                 //ErrorResult = BL.checkErrorinDatatable(DtInsert1);
                 //if (ErrorResult == "No Error" || ErrorResult == "No Records")
                 //{

                 MessageBox.Show("Schedule No" + " " + com1 + " " + "" + DtInsert1.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                 this.Close();
                 DataSet DS = new DataSet();
                 string s = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
                 DS = BL.SelectDOC(s);
                 int row = DS.Tables[0].Rows.Count;
                 if (row > 0)
                 {
                     FrmDocTypeRpt PurchaseNew1 = new FrmDocTypeRpt();
                     PurchaseNew1.Show();
                     PurchaseNew1.BringToFront();
                     //frmMain_Load("", new EventArgs());
                 }

                 DtData.Rows.Clear();
                 DtData1.Rows.Clear();
                 FlexGridSupSch.Rows.Count = 1;
                 GrdSchDt.Rows.Clear();
                 Cmbmonth.SelectedIndex = 0;
                 SW.SWCntrlsClear(this);
                 SW.SetFunctionalrights("Purchase", "PO Schedule");
                 SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                 StrAction = "Save";
                 SW.SWFormButtonStatus(this, "Save");
                 FillGrid("Fill");
                 FlexGridSupSch.Rows.Count = 2;
                 int CurrentRow = FlexGridSupSch.Row;
                 //DTPDUE1.CustomFormat = "";
                 FlexGridSupSch[CurrentRow, 6] = "Click";
                 textreadonly(TxtLocationCode, TxtSupCode, TxtPONo, "add");
                 SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
                 DTP3.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                 //filter();
                 if (app == 1)
                 {
                     this.Close();
                 }

             }
             else
             {
                 StrAction = "Update";
                 CmbStatus.Text = "Approved";
                 InsertTable(StrAction);
             }
        }
        private void InsertTable(string FlagType)
        {

            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            string com = TxtLocationCode.Text + TxtSchNo.Text + '/' + TxtSchAcc.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("ScheduleNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("CustomerPartNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("POQty", typeof(double)));
            DtData.Columns.Add(new DataColumn("ScheduleQty", typeof(double)));
            DtData.Columns.Add(new DataColumn("UOM", typeof(string)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(string)));
            DtData.Columns.Add(new DataColumn("Amount", typeof(double)));
            DtData.Columns.Add(new DataColumn("PerRate", typeof(double)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));

            for (int i = 0; i < FlexGridSupSch.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                if (Convert.ToDouble(FlexGridSupSch[i + 1, 5]) > 0)
                {
                    DRow["ScheduleNo"] = Convert.ToString(com);
                    DRow["ItemCode"] = Convert.ToString(FlexGridSupSch[i + 1, 1]);
                    DRow["CustomerPartNo"] = Convert.ToString(FlexGridSupSch[i + 1, 3]);
                    DRow["POQty"] = Convert.ToDouble(FlexGridSupSch[i + 1, 4]);
                    DRow["ScheduleQty"] = Convert.ToDouble(FlexGridSupSch[i + 1, 5]);
                    DRow["UOM"] = Convert.ToString(FlexGridSupSch[i + 1, 7]);
                    DRow["Remarks"] = Convert.ToString(FlexGridSupSch[i + 1, 8]);
                    DRow["Amount"] = Convert.ToDouble(FlexGridSupSch[i + 1, 9]);
                    DRow["PerRate"] = Convert.ToDouble(FlexGridSupSch[i + 1, 10]);
                    DRow["SINO"] = Convert.ToInt32(i + 1);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                    DtAllocate1 = DtData1;
                }
            }
            DtAllocate1 = DtData1;

            DtInsert = BL.SupSchHd(com.ToString(), TxtSchAcc.Text, TxtSchDt.Text, TxtSupCode.Text, TxtPONo.Text, TxtPODt.Text, SW.Combobox(Cmbmonth.Text), TxtYr.Text, TxtRemarks.Text,
             TxtSchNo.Text, MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), FlagType, DtAllocate,
             DtAllocate1, TxtLocationCode.Text, DTPDUE.Text, DTPFrom.Text, DTPTo.Text, CmbStatus.Text, SchQty.Text);

            MessageBox.Show("Schedule No" + " " + com + " " + "" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
            DtData.Rows.Clear();
            DtData1.Rows.Clear();
            FlexGridSupSch.Rows.Count = 1;
            GrdSchDt.Rows.Clear();
            Cmbmonth.SelectedIndex = 0;
            SW.SWCntrlsClear(this);
            SW.SetFunctionalrights("Purchase", "PO Schedule");
            SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            FillGrid("Fill");
            FlexGridSupSch.Rows.Count = 2;
            int CurrentRow = FlexGridSupSch.Row;
            // DTPDUE1.CustomFormat = "";
            FlexGridSupSch[CurrentRow, 5] = "Click";
            textreadonly(TxtLocationCode, TxtSupCode, TxtPONo, "add");
            SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
            DTP3.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
            //filter();
            if (app == 1)
            {
                this.Close();
            }


        }

        public void DisplayInner(string FlagType, String SchNo)
        {
            DataTable Dt = new DataTable();
            DataRow DRow = null;
            DtData1.Rows.Clear();
            string com = TxtLocationCode.Text + TxtSchNo.Text + "/" + TxtSchAcc.Text;
            Dt = BL.SupSchselect(FlagType, SchNo,"","","","","", "","","");
            if (Dt.Rows.Count > 0)
            {
                for (int i = 0; i < Dt.Rows.Count; i++)
                {
                    DRow = DtData1.NewRow();
                    DRow["PoNo"] = Dt.Rows[i]["PoNo"].ToString();
                    DRow["ItemCode"] = Dt.Rows[i]["ItemCode"].ToString();
                    DRow["ScheduleDate"] = Dt.Rows[i]["ScheduleDate"].ToString();
                    DRow["ScheduleQty"] = Dt.Rows[i]["ScheduleQty"].ToString();
                    DRow["ScheduleNo"] = Dt.Rows[i]["ScheduleNo"].ToString();
                    DRow["RowNo"] = Dt.Rows[i]["RowNo"].ToString();                       
                    DRow["SINO"] = Dt.Rows[i]["SINO"].ToString();
                    DtData1.Rows.Add(DRow);
                   
                }
            }
           
     

        }

        private void FrmSupSch_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Purchase", "PO Schedule");
            SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            TxtSchDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TxtSchAcc.Text = Convert.ToString(SW.STGenAccYear().ToString());
            
            SW.SWDatePicker(this);
            SW.SWFormColor(this);
            SW.SWLabelColor(this);
            SW.SWGridColor(GrdSchDt);
            SW.SWRowHeaderNo(GrdSchDt);
        
            SW.SWRowHeaderNocomp(FlexGridSupSch);
            FlexGridSupSch.Enabled = true;
            SW.SWFormButtonStatus(this, "");

            DataTable MainPart = new DataTable();
            // 1002 is C011_ParamDetails - C010_ParamId - Approval Status
            MainPart = BL.SelectAppSetup("", "Load", 1002);
            if (MainPart.Rows.Count > 0)
            {
                cmbApprovalStatus.DataSource = MainPart;
                cmbApprovalStatus.ValueMember = "paramDtlID";
                cmbApprovalStatus.DisplayMember = "displayValue";
            }
            if (Data != "1")
            {
                DtData1.Columns.Add(new DataColumn("ScheduleNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("PoNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ScheduleDate", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ScheduleQty", typeof(double)));
                DtData1.Columns.Add(new DataColumn("RowNo", typeof(int)));
                DtData1.Columns.Add(new DataColumn("SINO", typeof(int)));
                LblLoc.Visible = true;
                lbls1.Visible = true;
                lbls2.Visible = true;
                Lbls3.Visible = true;
                label3.Visible = false;
                LblHelp.Visible = false;
                label2.Visible = false;
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
                DTP3.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                //CmbPageSize.SelectedIndex = 0;
                //this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                //Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                //TxtPageNo.Text = "1";
                FlexGridSupSch.Cols[8].Editor = this.textBox1;
                FlexGridSupSch.Cols[5].Editor = this.textBox2;
                Cmbmonth.SelectedIndex = 0;
                TxtLocationCode.Focus();
            }
            //DTPDUE1.Text = "";
        }

        private void FillGrid(string Event)
        
        {
            //FlexGrdSSuppSch.Rows.Count = 1;
            DataTable dt = new DataTable();
            if (Event == "Fill")
            {
                dt = BL.SupSchselect("FillGrid", "","","","","","", MdlAuto.StrAccYear, CurrentPageIndex.ToString(), CmbPageSize.Text);
            }
            else if (Event == "Process")
            {
                dt = BL.SupSchselect("Process", TxtSSchNo.Text, TxtSLocationCode.Text, TxtItemCode.Text, TextSupCode.Text, TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear, TxtScheduleMonth.Text, "");

            }
            else if (Event == "Show")
            {
                dt = BL.SupSchselect("Fill", "", "", "", "", "", "", MdlAuto.StrAccYear, "", "");

            }

            FillData(dt);
           

        }

        private void FillData(DataTable FillDt)
        {
           // FlexGrdSSuppSch.Rows.Count = 9;
            //FlexGrdSSuppSch.Rows.Count = 1;
            if (FillDt.Rows.Count > 0)
            {
                FlexGrdSSuppSch.DataSource = FillDt;
                SW.SWRowHeaderNocomp(FlexGrdSSuppSch);
            }
            else
            {
                FlexGrdSSuppSch.DataSource = FillDt;
                FlexGrdSSuppSch.Refresh();
            }
                /*for (int i = 0; i < FillDt.Rows.Count; i++)
                {
                    FlexGrdSSuppSch.Rows.Add();
                    FlexGrdSSuppSch[i + 1, 0] = FillDt.Rows[i]["RowNumber"].ToString();
                    FlexGrdSSuppSch[i + 1, 1] = FillDt.Rows[i]["ScheduleNo"].ToString();
                    FlexGrdSSuppSch[i + 1, 2] = FillDt.Rows[i]["SupplierCode"].ToString();
                    FlexGrdSSuppSch[i + 1, 3] = SW.SWGet_Name("PartyName", "Tbl_VendorHd", "PartyCode", FillDt.Rows[i]["SupplierCode"].ToString());
                    FlexGrdSSuppSch[i + 1, 9] = FillDt.Rows[i]["LocationCode"].ToString();
                    FlexGrdSSuppSch[i + 1, 4] = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", FillDt.Rows[i]["LocationCode"].ToString());
                    FlexGrdSSuppSch[i + 1, 5] = FillDt.Rows[i]["ItemCode"].ToString();
                    FlexGrdSSuppSch[i + 1, 6] = FillDt.Rows[i]["Approval"].ToString();
                }*/


           
            

        }

        private void txtSupCode_DoubleClick(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("Supplier");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupSch");
                 FrmV.ShowDialog(this);
            }

        }

        private void txtSupCode_KeyDown(object sender, KeyEventArgs e)
        {
            if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Supplier");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupSch");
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



        private void txtSupCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Supplier");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupSch");
                 FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;

        }

        private void TxtSchDt_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;


        }

        private void txtPONO_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("PONO");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupSch");
                 FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;

        }

        private void txtPODt_KeyPress(object sender, KeyPressEventArgs e)
        {

            int keyascii = 0;
            keyascii = Convert.ToInt32(e.KeyChar);
            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
            {
                if (SW.SWDateChar(keyascii) != 0)
                {
                    SW.SWDate(keyascii, TxtPODt);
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

        private void Cmbmonth_KeyPress(object sender, KeyPressEventArgs e)
        {

            e.Handled = true;
        }


        private void txtYr_KeyPress(object sender, KeyPressEventArgs e)
        {

            SW.SWNumeric(Convert.ToString(TxtYr.Text), e);
           // e.Handled = true;

        }

        private void txtSupCode_Enter(object sender, EventArgs e)
        {

            if (BtnSubmit.Text == "&Submit")
            {
                LblHelp.Visible = true;
            }

        }

        private void txtSupCode_Leave(object sender, EventArgs e)
        {

           
                LblHelp.Visible = false;
            
        }

        private void ChkQty()
        {
            int CurrentRow = FlexGridSupSch.Row;
            if (CurrentRow >= 1)
            {
                if (FlexGridSupSch.ColSel == 5)
                {
                    Double _Po, _Qty;
                    _Po = Convert.ToDouble(FlexGridSupSch[CurrentRow, 4]);
                    _Qty = Convert.ToDouble(FlexGridSupSch[CurrentRow, 5]);
                    if (_Po != 0)
                    {
                        if (_Po < _Qty)
                        {
                            MessageBox.Show("Schedule Qty should not be greater than PO Qty", SW.strCompanyName);
                            FlexGridSupSch[CurrentRow, 5] = 0.00;
                        }
                    }
                }
            }
        }

        private void GridSupSch_CellEnter(object sender, DataGridViewCellEventArgs e)
        {

            ChkQty();

        }


        private void TxtSchNo_Validated(object sender, EventArgs e)
        {

            if (TxtSchNo.Text != "")
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (SW.ChkRepeatData("Tbl_SupplierScheduleHd", "ScheduleNo", TxtLocationCode.Text + TxtSchNo.Text + "/" + TxtSchAcc.Text) == false)
                    {
                        TxtSchNo.Text = "";
                        TxtSchNo.Focus();
                    }
                }
            }
        }




        public void DataTable_Read()
        {
            CodeGen();
            int CurrentRow = FlexGridSupSch.Row;
            InnerDataDel(DtData1);
            for (int i = 0; i < GrdSchDt.RowCount - 1; i++)
            {
                DRow1 = DtData1.NewRow();
                DRow1["ScheduleNo"] = TxtLocationCode.Text + TxtSchNo.Text + "/" + TxtSchAcc.Text;
                DRow1["PoNo"] = TxtPONo.Text;
                DRow1["ItemCode"] = Convert.ToString(FlexGridSupSch[CurrentRow, 1]);
                if (Convert.ToString(GrdSchDt.Rows[i].Cells[0].Value) != "")
                {
                    DRow1["ScheduleDate"] = (Convert.ToDateTime(GrdSchDt.Rows[i].Cells[0].Value).ToString("dd/MM/yyyy"));
                }
                else
                {
                    DRow1["ScheduleDate"] = Convert.ToString(GrdSchDt.Rows[i].Cells[0].Value);
                }
                DRow1["ScheduleQty"] = Convert.ToString(GrdSchDt.Rows[i].Cells[1].Value);
                DRow1["SINO"] = Convert.ToInt16(i + 1);
                DRow1["RowNo"] = Convert.ToInt16(i);
                DtData1.Rows.Add(DRow1);
                DtAllocate1 = DtData1;
            }

        }

        private void InnerDataDel(DataTable DT1)
        {
            int CurrentRow = FlexGridSupSch.Row;
            string VntSchNo;
            VntSchNo = TxtLocationCode.Text + Convert.ToString(TxtSchNo.Text) + "/" + Convert.ToString(TxtSchAcc.Text);
            int j = 0;
            j = DT1.Rows.Count;
            if ((j > 0))
            {
                while ((j > 0))
                {
                    string PoNo = TxtPONo.Text;
                    string ItemCode = Convert.ToString(FlexGridSupSch[CurrentRow, 1]);
                    if ((DtData1.Rows[j - 1]["ScheduleNo"].ToString() == VntSchNo & DtData1.Rows[j - 1]["PoNo"].ToString() == PoNo & DtData1.Rows[j - 1]["ItemCode"].ToString() == ItemCode))
                    {
                        DtData1.Rows.Remove(DtData1.Rows[j - 1]);
                    }
                    j -= 1;
                }
            }

        }

        private void InnerDataDelF2(DataTable DT1, String PoNo, String ItemCode)
        {

            string VntSchNo = TxtLocationCode.Text + Convert.ToString(TxtSchNo.Text) + "/" + Convert.ToString(TxtSchAcc.Text);
            int j = 0;
            j = DT1.Rows.Count;
            if ((j > 0))
            {
                while ((j > 0))
                {
                    if ((DtData1.Rows[j - 1]["ScheduleNo"].ToString() == VntSchNo & DtData1.Rows[j - 1]["PoNo"].ToString() == PoNo & DtData1.Rows[j - 1]["ItemCode"].ToString() == ItemCode))
                    {
                        DtData1.Rows.Remove(DtData1.Rows[j - 1]);
                    }
                    j -= 1;
                }
            }

        }

        private void btnOk_Click(object sender, EventArgs e)
        {
          
            int CurrentRow = FlexGridSupSch.Row;
            if (SW.SWGridValidate(GrdSchDt))
            {
                Double _Amount, _GridAmount, _TotAmt;
                _TotAmt = 0;
                for (int i = 0; i < GrdSchDt.RowCount - 1; i++)
                {
                    _Amount = Convert.ToDouble(GrdSchDt.Rows[i].Cells[1].Value);
                    GrdSchDt.Rows[i].Cells[1].Value = Convert.ToDouble(_Amount);
                    _GridAmount = Convert.ToDouble(GrdSchDt.Rows[i].Cells[1].Value);
                    _TotAmt = _TotAmt + _GridAmount;
                    Txttotal.Text = _TotAmt.ToString();
                }
                double qty = Convert.ToDouble(FlexGridSupSch[CurrentRow, 5]);
                double count = 0.0;
                double a = 0.0;
                for (int i = 0; i < GrdSchDt.Rows.Count - 1; i++)
                {
                    if (Convert.ToString(GrdSchDt.Rows[i].Cells[0].Value) == "" || Convert.ToString(GrdSchDt.Rows[i].Cells[0].Value) == null)
                    {
                        MessageBox.Show("Schedule Date should not be empty Row No::" + (i + 1), SW.strCompanyName);
                        goto Skip;
                    }
                    else
                    {
                        count = Convert.ToDouble(GrdSchDt.Rows[i].Cells[1].Value);
                        a = a + count;
                    }
                    if (Cmbmonth.Text.ToString() != Convert.ToDateTime(GrdSchDt.Rows[i].Cells[0].Value).ToString("MMM"))
                    {
                        MessageBox.Show(" Schedule date should be for Schedule Month:" + Cmbmonth.Text , SW.strCompanyName);
                        return;
                    }
                    if (TxtYr.Text.ToString() != Convert.ToDateTime(GrdSchDt.Rows[i].Cells[0].Value).ToString("yyyy"))
                    {
                        MessageBox.Show(" Schedule date should be for Schedule year:" + TxtYr.Text , SW.strCompanyName);
                        return;
                    }
                    if (SW.SWGet_Name("Valid", "ViwSupPoAmd", "PoNo", TxtPONo.Text).ToString() == "")
                    {
                        MessageBox.Show(" PO Amendment Waiting For Approval :" + TxtPONo.Text, SW.strCompanyName);
                        return;
                    }
                    if (Convert.ToDateTime(GrdSchDt.Rows[i].Cells[0].Value) > Convert.ToDateTime(SW.SWGet_Name("Valid", "ViwSupPoAmd", "PoNo", TxtPONo.Text)))
                    {
                        MessageBox.Show(" PO Valid date Greater than Schedule date :" + Convert.ToDateTime(SW.SWGet_Name("Valid", "ViwSupPoAmd", "PoNo", TxtPONo.Text)).ToString("dd/MM/yyyy"), SW.strCompanyName);
                        return;
                    }

                }
               
               



                if (qty == a)
                {
                    DataTable_Read();
                    Visibletrue();
                    groupBox1.Visible = true;
                    groupBox2.Visible = true;
                    groupBox3.Visible = true;
                    GrpInnSchedule.Visible = false;
                    FlexGridSupSch.Visible = true;
                    GrdSchDt.Visible = false;
                    LblHelp.Visible = false;
                    LblDate.Visible = false;
                    FlexGridSupSch.Col = 8;
                }
                else
                {
                    MessageBox.Show("Total Quantity mismatch with Schedule Quantity::" + qty, SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
        Skip:
            return;

        }

        private void Visibletrue()
        {
            foreach (Control ReadOblyFl in this.Controls)
            {
                if (ReadOblyFl is TextBox)
                    ((TextBox)ReadOblyFl).Visible = true;
                if (ReadOblyFl is Label)
                    ((Label)ReadOblyFl).Visible = true;
                if (ReadOblyFl is ComboBox)
                    ((ComboBox)ReadOblyFl).Visible = true;
                if (ReadOblyFl is DateTimePicker)
                    ((DateTimePicker)ReadOblyFl).Visible = true;
            }
            LblHelp.Visible = false;
        }

        private void Visiblefalse()
        {
            foreach (Control ReadOblyFl in this.Controls)
            {
                if (ReadOblyFl is TextBox)
                    ((TextBox)ReadOblyFl).Visible = false;
                if (ReadOblyFl is Label)
                    ((Label)ReadOblyFl).Visible = false;
                if (ReadOblyFl is ComboBox)
                    ((ComboBox)ReadOblyFl).Visible = false;
                if (ReadOblyFl is DateTimePicker)
                    ((DateTimePicker)ReadOblyFl).Visible = false;
            }
        }

        private void btnCancle_Click(object sender, EventArgs e)
        {

            FlexGridSupSch.Visible = true;
            GrpInnSchedule.Visible = false;
            GrdSchDt.Visible = false;
            Visibletrue();
            groupBox1.Visible = true;
            groupBox2.Visible = true;
            groupBox3.Visible = true;
            LblHelp.Visible = false;
            LblDate.Visible = false;
            FlexGridSupSch.Col = 8;
          

        }

        private void FillInnerGrid(DataTable DataTab, string st)
        {
            int CurrentRow = FlexGridSupSch.Row;
          
            if (Convert.ToString(FlexGridSupSch[CurrentRow, 1]) != string.Empty)
            {
                string str = null;
                str = DataTab.ToString();
                if (st == "DtData1")
                {
                    GrdSchDt.Rows.Clear();
                    int inti = 0;
                    int intj = 0;
                    intj = DataTab.Rows.Count;
                    int intr = 0;
                    intr = 0;
                    for (inti = 0; inti <= intj - 1; inti++)
                    {
                        if ((DtData1.Rows[inti]["ScheduleNo"].ToString() == TxtLocationCode.Text + TxtSchNo.Text + "/" + TxtSchAcc.Text.Trim()) & (DtData1.Rows[inti]["PoNo"].ToString() == TxtPONo.Text) & (DtData1.Rows[inti]["ItemCode"].ToString() == Convert.ToString(FlexGridSupSch[CurrentRow, 1])))
                        {
                            GrdSchDt.Rows.Add();
                            GrdSchDt.Rows[intr].Cells[0].Value = Convert.ToDateTime(DataTab.Rows[inti]["ScheduleDate"]).ToString("dd/MM/yyyy");
                            GrdSchDt.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["ScheduleQty"].ToString();
                            intr += 1;
                        }
                    }
                }
            }

        }

        private void GrdSchDt_KeyDown(object sender, KeyEventArgs e)
        {

            int CurrentRow = FlexGridSupSch.Row;
            int keyCode = (int)Keys.F2;
            if ((int)e.KeyCode == keyCode)
            {
                if (GrdSchDt.Rows.Count > 0)
                {
                    String PoNo, ItemCode;
                    PoNo = TxtPONo.Text;
                    ItemCode = Convert.ToString(FlexGridSupSch[CurrentRow, 1]);
                    InnerDataDelF2(DtData1, PoNo, ItemCode);
                    SW.STRowDelete(GrdSchDt);
                }
            }
            SW.SWRowHeaderNo(GrdSchDt);

        }

        private void InnerTotal()
        {
            Double _Amount, _GridAmount, _TotAmt;
            _TotAmt = 0;
            for (int i = 0; i < GrdSchDt.RowCount - 1; i++)
            {
                _Amount = Convert.ToDouble(GrdSchDt.Rows[i].Cells[1].Value);
                GrdSchDt.Rows[i].Cells[1].Value = Convert.ToDouble(_Amount);
                _GridAmount = Convert.ToDouble(GrdSchDt.Rows[i].Cells[1].Value);
                _TotAmt = _TotAmt + _GridAmount;
                Txttotal.Text = _TotAmt.ToString();
            }
        }

        private void GrdSchDt_CellEnter(object sender, DataGridViewCellEventArgs e)
        {


            if (GrdSchDt.CurrentCell.ColumnIndex == 0 || GrdSchDt.CurrentCell.ColumnIndex == 1)
            {
                InnerTotal();
                if (Convert.ToString(GrdSchDt.CurrentRow.Cells[0].Value) != "")
                {

                    if (SW.EntryDtChkLess("Schedule Date", Convert.ToDateTime(TxtSchDt.Text), Convert.ToDateTime(GrdSchDt.CurrentRow.Cells[0].Value), "PoSchedule  Date") == false)
                    {
                        GrdSchDt.CurrentRow.Cells[0].Value = "";
                        GrdSchDt.Focus();

                    }
                }
            }
            if (GrdSchDt.RowCount > 1)
            {
                LblInnDelRow.Visible = true;
            }
            else
            {
                LblInnDelRow.Visible = false;
            }
            if (Convert.ToString(GrdSchDt.CurrentRow.Cells[0].Value) != "")
            {
                GrdSchDt.CurrentRow.Cells[0].ReadOnly = false;
                GrdSchDt.CurrentRow.Cells[1].ReadOnly = false;
            }
            else
            {
                GrdSchDt.CurrentRow.Cells[1].ReadOnly = true;
            }

        }

        private void GrdSchDt_CellLeave(object sender, DataGridViewCellEventArgs e)
        {

            if (GrdSchDt.CurrentCell.ColumnIndex == 0 || GrdSchDt.CurrentCell.ColumnIndex == 1)
            {
                InnerTotal();
                if (Convert.ToString(GrdSchDt.CurrentRow.Cells[0].Value) != "")
                {

                    if (SW.EntryDtChkLess("Schedule Date", Convert.ToDateTime(TxtSchDt.Text), Convert.ToDateTime(GrdSchDt.CurrentRow.Cells[0].Value), "PoSchedule Date") == false)
                    {
                        GrdSchDt.CurrentRow.Cells[0].Value = "";
                        GrdSchDt.Focus();

                    }
                }
                if (GrdSchDt.RowCount > 1)
                {
                    LblInnDelRow.Visible = true;
                }
                else
                {
                    LblInnDelRow.Visible = false;
                }
            }

        }



        private void TxtSchDt_Enter(object sender, EventArgs e)
        {
            //   SW.VisibleF1Hlp(LblS4, LblDate, 0);
            LblDate.Visible = true;

        }

        private void TxtSchDt_Leave(object sender, EventArgs e)
        {

            LblDate.Visible = false;
            if (TxtSchDt.Text.Length < 10)
            {
                SW.IsDate(TxtSchDt.Text);
                TxtSchDt.Clear();
                TxtSchDt.Focus();
            }

        }

        private void txtPODt_Enter(object sender, EventArgs e)
        {

            //  SW.VisibleF1Hlp(LblS6, LblDate, 0);
            LblDate.Visible = true;

        }

        private void txtPODt_Leave(object sender, EventArgs e)
        {

            LblDate.Visible = false;
            if (TxtPODt.Text.Length < 10)
            {
                SW.IsDate(TxtPODt.Text);
                TxtPODt.Clear();
                TxtPODt.Focus();
            }
            else if (TxtPODt.Text != "")
            {
                if (SW.EntryDtChkGrt("Purchase Order Date", Convert.ToDateTime(TxtSchDt.Text), Convert.ToDateTime(TxtPODt.Text), "Schedule Date") == false)
                {
                    TxtPODt.Text = "";
                    TxtPODt.Focus();
                }
            }

        }

        private void FrmSupSch_KeyPress(object sender, KeyPressEventArgs e)
        {

            if (e.KeyChar == 13)
            {
                SW.SWFormKeyPress(this, e.KeyChar);
            }
            else if (e.KeyChar == 39)
            {
                e.Handled = true;
            }
            SW.EscapeEvent(this, e);

        }

        private void txtSupName_KeyPress(object sender, KeyPressEventArgs e)
        {

            e.Handled = true;

        }

        private void txtPONO_DoubleClick(object sender, EventArgs e)
        {

            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("PONO");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupSch");
                 FrmV.ShowDialog(this);
            }

        }

        private void txtPONO_Enter(object sender, EventArgs e)
        {

            if (BtnSubmit.Text == "&Submit")
            {
                label2.Visible = true;
            }

        }

        private void txtPONO_KeyDown(object sender, KeyEventArgs e)
        {

            if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("PONO");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupSch");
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

        private void txtPONO_Leave(object sender, EventArgs e)
        {
            label2.Visible = false;

        }

        private bool ChkInnerGridQty(DataTable DataTab)
        {
            string ItemCode;
            Double Schqty = 0, SchDtQty = 0;
            bool StrFlag = true;
            try
            {
                for (int i = 0; i < FlexGridSupSch.Rows.Count - 1; i++)
                {
                    if (Convert.ToDouble(FlexGridSupSch[i + 1, 5]) > 0)
                    {
                        ItemCode = Convert.ToString(FlexGridSupSch[i + 1, 1]);
                        Schqty = Convert.ToDouble(FlexGridSupSch[i + 1, 5]);
                        StrFlag = true;
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        SchDtQty = 0;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData1.Rows[inti]["ScheduleNo"].ToString() == TxtLocationCode.Text + TxtSchNo.Text +
                                "/" + TxtSchAcc.Text.Trim()) & (DtData1.Rows[inti]["ItemCode"].ToString() == ItemCode))
                            {
                                SchDtQty = SchDtQty + Convert.ToDouble(DataTab.Rows[inti]["ScheduleQty"].ToString());
                                intr += 1;
                            }
                            if (Cmbmonth.Text.ToString() != Convert.ToDateTime(DtData1.Rows[inti]["ScheduleDate"]).ToString("MMM"))
                            {
                                MessageBox.Show("Schedule Month and Inner Date Month Mismatch in Row No::" + (i + 1), SW.strCompanyName);
                                StrFlag = false;
                                goto End;
                            }
                            if (TxtYr.Text.ToString() != Convert.ToDateTime(DtData1.Rows[inti]["ScheduleDate"]).ToString("yyyy"))
                            {
                                MessageBox.Show("Schedule Month and Inner Date Year Mismatch in Row No::" + (i + 1), SW.strCompanyName);
                                StrFlag = false;
                                goto End;
                            }
                        }
                        if (Schqty != SchDtQty)
                        {
                            MessageBox.Show("Schedule Quantity and Inner Quantity in Row No::" + (i + 1), SW.strCompanyName);
                            StrFlag = false;
                            goto End;
                        }                       
                       

                        SchDtQty = 0;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        End:
            return StrFlag;
        }

        private void Cmbmonth_KeyDown(object sender, KeyEventArgs e)
        {

            int ascii = Convert.ToInt16(e.KeyCode);
            if (ascii != 38 && ascii != 40)
            {
                e.Handled = true;
            }

        }

        private void txtSchAcc_KeyDown(object sender, KeyEventArgs e)
        {

            e.Handled = true;

        }

        private void txtSchAcc_KeyPress(object sender, KeyPressEventArgs e)
        {

            e.Handled = true;

        }

        private void txtSupName_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;

        }

        private void TxtInnMatCode_KeyDown(object sender, KeyEventArgs e)
        {

            e.Handled = true;

        }

        private void TxtInnMatCode_KeyPress(object sender, KeyPressEventArgs e)
        {

            e.Handled = true;

        }

        private void TxtInnMatName_KeyDown(object sender, KeyEventArgs e)
        {

            e.Handled = true;

        }

        private void TxtInnMatName_KeyPress(object sender, KeyPressEventArgs e)
        {

            e.Handled = true;

        }

        private void txtschqty_KeyDown(object sender, KeyEventArgs e)
        {

            e.Handled = true;

        }

        private void txtschqty_KeyPress(object sender, KeyPressEventArgs e)
        {

            e.Handled = true;

        }

        private void Txttotal_KeyDown(object sender, KeyEventArgs e)
        {

            e.Handled = true;

        }

        private void Txttotal_KeyPress(object sender, KeyPressEventArgs e)
        {

            e.Handled = true;

        }




        private void FrmSupSch_FormClosing(object sender, FormClosingEventArgs e)
        {
            SW.FormClosing(e);
            e.Cancel = true;
            SW.SetFunctionalrights("Purchase", "PO Schedule");
            //SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");

        }

        //private void DTP2_Validated(object sender, EventArgs e)
        //{

        //    if (TxtPODt.Text != "")
        //    {
        //        if (SW.EntryDtChkGrt("Purchase Order Date", Convert.ToDateTime(TxtSchDt.Text), Convert.ToDateTime(TxtPODt.Text), "Schedule Date") == false)
        //        {
        //            TxtPODt.Text = "";
        //            TxtPODt.Focus();
        //        }
        //    }
        //}

        private void BtnSubmit_Click(object sender, EventArgs e)
        {

            if (BtnSubmit.Text == "&Submit")
            {
                
                    CodeGen();
                    if (SW.ChkRepeatData("Tbl_SupplierScheduleHd", "ScheduleNo", TxtLocationCode.Text + TxtSchNo.Text + "/" + TxtSchAcc.Text))
                    {
                        StrAction = "Save";
                        CmbStatus.Text = "Pending";
                    }
                
               
            }
            else if (BtnSubmit.Text == "&Update")
            {
                StrAction = "Update";
                
            }
            else if (BtnSubmit.Text == "&Approve")
            {
                StrAction = "Approve";
            }

            Cmbmonth.Enabled = true;
            FlexGridSupSch.Enabled = true;
         
            for (int i = 0; i < FlexGridSupSch.Rows.Count - 1; i++)
            {
                if (Convert.ToDouble(FlexGridSupSch[i + 1, 4]) > 0)
                {
                    FlexGridSupSch.Tag = "SSOOOOSOOO";
                }
                else
                {
                    FlexGridSupSch.Tag = "SSOOOOSOOO";

                }


           }
          
               if ((SW.ValidateForm(this)) && (SW.SWFlxGridValidate(FlexGridSupSch)))
                {

                    if (ChkInnerGridQty(DtData1) == false)
                    {
                        return;
                    }
                    if (ChkInnerQty() == false)
                    {
                        return;
                    }
                    if (StrAction == "Save")
                    {
                        if (SW.ChkRepeatDataThree("Tbl_SupplierScheduleHd", "PONO", TxtPONo.Text, "ScheduleMonth", Cmbmonth.Text, "ScheduleYear", TxtYr.Text) == true)
                        {
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                            }
                        }
                        else { MessageBox.Show("PO already grenerated for this Month "); }
                    }
                    
                    if (StrAction == "Update")
                    {
                        if (SW.ChkRepeatDataThree("Tbl_SupplierScheduleHd", "ScheduleNo", TxtLocationCode.Text + TxtSchNo.Text + '/' + TxtSchAcc.Text, "ScheduleMonth", Cmbmonth.Text, "Approval", "Approved") == true)
                        {
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                            }
                        }
                        else { MessageBox.Show(" This ScheduleNo is Already Approved "); }
                    }

                   if(StrAction == "Approve")
                   {
                       if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                       {
                           ChangeRecord(StrAction);
                       }
                   }
                    
                }
                GrdSchDt.Focus();
            

        }

        private void TxtSSchNo_DoubleClick(object sender, EventArgs e)
        {

            Callsearch("SSupSch");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupSch");
             FrmV.ShowDialog(this);

        }

        //private void TxtSSchNo_Enter(object sender, EventArgs e)
        //{

        //    if (TxtSSchNo.Text == "Press F1 For Choose")
        //    {
        //        TxtSSchNo.Text = "";
        //        TxtSSchNo.ForeColor = Color.Gray;
        //    }

        //}

        private void TxtSSchNo_KeyDown(object sender, KeyEventArgs e)
        {

            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SSupSch");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupSch");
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

        private void TxtSSchNo_KeyPress(object sender, KeyPressEventArgs e)
        {

            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("SSupSch");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupSch");
                 FrmV.ShowDialog(this);
            }
            e.Handled = true;

        }

        //private void TxtSSchNo_Leave(object sender, EventArgs e)
        //{
        //    if (TxtSSchNo.Text.Length == 0)
        //    {
        //        TxtSSchNo.Text = "Press F1 For Choose";
        //        TxtSSchNo.ForeColor = Color.Gray;

        //    }
        //}

        private void TxtSSchNo_TextChanged(object sender, EventArgs e)
        {

            //if (TxtSSchNo.Text != "")
            //{
            //    FillGrid("Textchanged");
            //}
        }




        private void FrmSupSch_Activated(object sender, EventArgs e)
        {

            String Temp = "";
            //Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAdmin", "Parent", "Customer Work Order", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
            if (Temp == "")
            {
                MdlAuto.StrUpate = "1";
            }
            else
            {
                MdlAuto.StrUpate = "1";
            }
            String Temp1 = "";
            //Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAdmin", "Parent", "Customer Work Order", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
            if (Temp1 == "")
            {
                MdlAuto.StrDelete = "0";
            }
            else
            {
                MdlAuto.StrDelete = "0";
            }

        }

        private void BtnGCancel_Click(object sender, EventArgs e)
        {

            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                SW.SetFunctionalrights("Purchase", "PO Schedule");
             
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                DtData.Rows.Clear();
                DtData1.Rows.Clear();
                GrdSchDt.Rows.Clear();
                FlexGridSupSch.Rows.Count = 1;
                SW.SWCntrlsClear(this);
                Cmbmonth.SelectedIndex = 0;
                BtnSubmit.Text = "&Submit";
                StrAction = "Save";
                FillGrid("Fill");
                FlexGridSupSch.Rows.Count = 2;
               int CurrentRow = FlexGridSupSch.Row;
                if (CurrentRow >= 0)
                {
                    FlexGridSupSch[CurrentRow, 6] = "Click";
                }
                textreadonly(TxtLocationCode, TxtSupCode, TxtPONo, "add");

                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                if (app == 1)
                {
                    this.Close();
                }
            }
          

        }

        private void TbCtrlSupplierSchedule_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (app == 1)
            {
                if (TbCtrlSupplierSchedule.SelectedTab.Text == "Edit")
                {
                    TbCtrlSupplierSchedule.SelectedTab = Add;
                }
            }

            
            if (TbCtrlSupplierSchedule.SelectedTab.Text == "Edit")
            {
                if (Convert.ToDouble(FlexGrdSSuppSch.Rows.Count) > 1)
                {
                    SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
                    DTP3.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                    //filter();
                    CmbPageSize.SelectedIndex = 0;
                    this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                    FillGrid("Fill");
                    //TxtPageNo.Text = "1";
                    this.CurrentPageIndex = 1;
                    TxtPageNo.Text = CurrentPageIndex.ToString();
                    FillGrid("Fill");
                    TxtScheduleMonth.Clear();
                    TxtSLocationName.Clear();
                    TxtSSchNo.Clear();
                    TxtItemCode.Clear();
                    TextSupCode.Clear();
                    TxtSLocationCode.Clear();
                    TxtItemName.Clear();



                }

                else
                {
                    FillGrid("Fill");
                    TxtPageNo.ReadOnly = true;
                    CmbPageSize.SelectedIndex = 0;
                    this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                    //TxtPageNo.Text = "1";
                    BtnFirst.Visible = false;
                    BtnLast.Visible = false;
                    BtnPrevious.Visible = false;
                    BtnNext.Visible = false;
                    FillGrid("Fill");
                    SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
                    DTP3.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                    //filter();
                }
            }
            else
            {
                if (StrAction == "Cancel")
                {

                    if (BtnSubmit.Text == "&Submit")
                    {
                        textreadonly(TxtLocationCode, TxtSupCode, TxtPONo, "add");

                    }

                    int CurrentRow = FlexGridSupSch.Row;
                    if (CurrentRow >= 1)
                    {
                        FlexGridSupSch[CurrentRow, 6] = "Click";
                    }

                }
            }

        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {

            FillGrid("Show");
            TxtSLocationCode.Text = "";
            TxtSSchNo.Focus();
            TxtSSchNo.Clear();
            TxtSLocationCode.Clear();
            //filter();
            SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
            DTP3.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
        }

        private void TxtSchNo_KeyPress(object sender, KeyPressEventArgs e)
        {

            e.Handled = true;

        }


        private void GrdSchDt_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {

            SW.SWRowHeaderNo(GrdSchDt);

        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {

            if (BtnSubmit.Text == "&Submit")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupSch");
                     FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }

        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {

            if (BtnSubmit.Text == "&Submit")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupSch");
                     FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {

            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupSch");
               //  FrmV.ShowDialog(this);
                FrmV.ShowDialog(this);
            }

        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
               label3.Visible = true;
            }
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                label3.Visible = false;

            }
        }

        private void FlexGridSupSch_Click(object sender, EventArgs e)
        {
            try
            {
                DataTable dt = new DataTable();
                int Currentrow = FlexGridSupSch.Row;
                if (Currentrow != -2)
                {
                    if (TxtPONo.Text != "")
                    {
                        if (FlexGridSupSch.ColSel == 6)
                        {
                            if (Cmbmonth.Text == "Select")
                            {
                                FlexGridSupSch.Col = 5;
                                MessageBox.Show("Select Schedule Month", SW.strCompanyName);
                                FlexGridSupSch.Col = 5;
                                Cmbmonth.Focus();
                            }
                            else
                            {
                                Monthcheck();
                            

                            }
                            if ((FlexGridSupSch.ColSel == 6) && (Cmbmonth.Text!="Select"))
                            {
                                if (Convert.ToDouble(FlexGridSupSch[Currentrow, 5]) > 0.00)
                                {
                                    TxtInnMatName.Text = Convert.ToString(FlexGridSupSch[Currentrow, 2]);
                                    TxtInnMatCode.Text = Convert.ToString(FlexGridSupSch[Currentrow, 1]);
                                    txtschqty.Text = Convert.ToString(FlexGridSupSch[Currentrow, 5]);
                                    FlexGridSupSch.Visible = false;
                                    GrdSchDt.Visible = true;
                                    GrpInnSchedule.Visible = true;
                                    if (DtData1.Rows.Count >= 1)
                                    {
                                        FillInnerGrid(DtData1, "DtData1");
                                    }
                                    InnerTotal();
                                    Visiblefalse();
                                    groupBox1.Visible = false;
                                    groupBox2.Visible = false;
                                    groupBox3.Visible = false;
                                }
                                else
                                {
                                    FlexGridSupSch.Col = 5;
                                    MessageBox.Show("Enter Schedule Qty", SW.strCompanyName);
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


        private void FlexGridSupSch_Enter(object sender, EventArgs e)
        {

            int CurrentRow = FlexGrdSSuppSch.Row;
            if (CurrentRow >= 1)
            {
                if (Convert.ToString(FlexGrdSSuppSch[CurrentRow, 1]) != "" || Convert.ToString(FlexGrdSSuppSch[CurrentRow, 1]) != null)
                {
                    if (FlexGrdSSuppSch.ColSel == 4)
                    {
                        ChkQty();
                    }
                }
            }
            LblCustHelp2.Visible = true;
            LblCustRowIns.Visible = true;
            LblCustDelRow.Visible = true;

        }

        private void FlexGrdSSuppSch_Click(object sender, EventArgs e)
        {
            try
            {
                
                if (FlexGrdSSuppSch.MouseRow > 0)
                {
                    int CurrentRow = FlexGrdSSuppSch.Row;
                    if (CurrentRow >= 1)
                    {
                        if (Convert.ToString(FlexGrdSSuppSch[CurrentRow, 1]) != "" || Convert.ToString(FlexGrdSSuppSch[CurrentRow, 1]) != null)
                        {
                            if (FlexGrdSSuppSch.ColSel == 7)
                            {
                                SW.SetFunctionalrights("Purchase", "PO Schedule");
                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                TxtLocationCode.Text = Convert.ToString(FlexGrdSSuppSch[CurrentRow, 4]);
                                TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                                string sp = Convert.ToString(FlexGrdSSuppSch[CurrentRow, 1]);
                                string[] sps;
                                sps = sp.Split("/".ToCharArray());
                                TxtSchNo.Text = sps[0].Substring(Convert.ToInt32(TxtLocationCode.Text.Length));
                                TxtSchAcc.Text = sps[1];
                                DisplayHeaderTable(sp);
                                DisplayDtTable(sp);
                                DisplayInner("SelectInner", sp);
                                TbCtrlSupplierSchedule.SelectedTab = Add;
                                SW.SWFormButtonStatus(this, "Update");
                                TbCtrlSupplierSchedule.Focus();
                                textreadonly(TxtLocationCode, TxtSupCode, TxtPONo, "update");
                                FlexGrdSSuppSch.Col = 1;
                            }
                            else if (FlexGrdSSuppSch.ColSel == 8)
                            {
                                int selectedrow = FlexGrdSSuppSch.Row;
                                StrAction = "Delete";
                                SW.SetFunctionalrights("Purchase", "PO Schedule");
                                if (Convert.ToString(FlexGrdSSuppSch[selectedrow, 6]) == "Approved")
                                {
                                    if (MdlAuto.StrDelete == "1")
                                    {
                                        MessageBox.Show("Delete not allowed", CompanyName);
                                        return;
                                    }
                                }
                                else { 
                                FlexGrdSSuppSch.Col = 1;
                                if (SW.ChkReverseData("Schedule", "Tbl_SupSchAmdHd", "SchNo", Convert.ToString(FlexGrdSSuppSch[CurrentRow, 1]), "", "", "Amendment"))
                                {

                                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {

                                        String StrDeleteErrorResult;
                                        DataTable DeleteDtData = new DataTable();
                                        DeleteDtData = BL.SupSchselect("Delete", Convert.ToString(FlexGrdSSuppSch[CurrentRow, 1]), "", "", "", "", "", MdlAuto.StrUserName, "", "");

                                        StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                        if (StrDeleteErrorResult == "547")
                                        {
                                            MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                        }
                                        else if (StrDeleteErrorResult == "No Error")
                                        {
                                            MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                            TxtSSchNo.Clear();
                                            FillGrid("Fill");
                                            DtData.Rows.Clear();
                                            DtData1.Rows.Clear();
                                            FlexGridSupSch.Rows.Count = 1;
                                            GrdSchDt.Rows.Clear();
                                            SW.SWCntrlsClear(this);
                                            StrAction = "Save";
                                            SW.SWFormButtonStatus(this, "Save");
                                            FillGrid("Fill");
                                            FlexGridSupSch.Rows.Count = 2;
                                            int Row = FlexGridSupSch.Row;
                                            FlexGridSupSch[Row, 6] = "Click";
                                            textreadonly(TxtLocationCode, TxtSupCode, TxtPONo, "add");
                                            SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
                                            DTP3.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                                            //filter();
                                            if (FlexGrdSSuppSch.Rows.Count > 1)
                                            {
                                                TxtPageNo.Text = "1";
                                                TxtPageNo.ReadOnly = false;
                                            }
                                            else
                                            {
                                                TxtPageNo.Text = "1";
                                                TxtPageNo.ReadOnly = true;

                                            }

                                        }
                                        else
                                        {
                                            MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                        }
                                    }

                                    }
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

        private void FlexGridSupSch_Leave(object sender, EventArgs e)
        {
            ChkQty();
        }

        private void FlexGridSupSch_KeyDown(object sender, KeyEventArgs e)
        {

            int selectedRow = FlexGridSupSch.Row;
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlexGridSupSch, FlexGridSupSch.Cols.Count, 13);
            }
            if (e.KeyCode == Keys.F2)
            {
                //if (MessageBox.Show("Do you want to Delete the Row?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                //{
                 InnerDataDel(DtData1);
                    SW.C1RowDelete(FlexGridSupSch);
                //}
            }
            if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(FlexGridSupSch);

            }
            if ((int)e.KeyCode == keyCode)
            {
                if (FlexGridSupSch.ColSel == 1)
                {
                     DataSet dt = new DataSet();
                            dt = BL.Purchasesettingscreenselectdt("SelectSuppF1", "");
                            int row1 = dt.Tables[0].Rows.Count;
                            if (row1 > 0)
                            {
                                if (Convert.ToInt32(dt.Tables[0].Rows[0]["SupplieritemF1"]) == 1)
                                {

                                    Callsearch("PONOItem");
                                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupSch");
                                    FrmV.ShowDialog(this);
                                }
                            }
                }
            }
        }



        #region pagination

        private void CalculateTotalPages(int PageSize)
        {
            PageDt = BL.SupSchselect("Fill", "","","","","","", MdlAuto.StrAccYear, "", "");
            int rowCount = PageDt.Rows.Count;
            this.TotalPage = rowCount / PageSize;
            if (rowCount % PageSize > 0) // if remainder is more than  zero 
            {
                this.TotalPage += 1;
            }

        }

        private void BtnPrevious_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = 1;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid("Fill");
        }

        private void BtnFirst_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex > 1)
            {
                this.CurrentPageIndex--;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid("Fill");
            }

        }

        private void BtnNext_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex < this.TotalPage)
            {
                this.CurrentPageIndex++;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid("Fill");

            }
        }

        private void BtnLast_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = TotalPage;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid("Fill");
        }

        private void TxtPageNo_TextChanged(object sender, EventArgs e)
        {
            if (FlexGrdSSuppSch.Rows.Count > 1)
            {

                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);

                    if (Convert.ToInt32(TxtPageNo.Text) > TotalPage)
                    {
                        MessageBox.Show(" Maximum pages are " + TotalPage + "");
                        if (this.TotalPage > 0)
                        {
                            this.CurrentPageIndex = 1;
                            TxtPageNo.Text = CurrentPageIndex.ToString();
                        }
                    }

                }
                else
                {
                    TxtPageNo.Clear();
                    TxtPageNo.Focus();
                }
            }
        }

        private void BtnGo_Click(object sender, EventArgs e)
        {
            if (Convert.ToDouble(FlexGrdSSuppSch.Rows.Count) > 1)
            {

                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    if (Convert.ToInt32(TxtPageNo.Text) - 1 < this.TotalPage)
                    {
                        CurrentPageIndex = Convert.ToInt32(TxtPageNo.Text);
                        FillGrid("Fill");
                    }
                }
                else
                {
                    MessageBox.Show("Page Number Should Not be Empty");
                }
            }
        }

      

        private void TxtPageNo_Validated(object sender, EventArgs e)
        {
            if (Convert.ToDouble(FlexGrdSSuppSch.Rows.Count) > 1)
            {

                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
                }
            }
        }

        private void TxtPageNo_KeyPress(object sender, KeyPressEventArgs e)
        {
         
            SW.PageNoNumeric(TxtPageNo, e);
        }

     


       
        #endregion

        private void GrdSchDt_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void FlexGridSupSch_CellButtonClick(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {

        }

        private void textreadonly(TextBox textvalue1, TextBox textvalue2, TextBox textvalue3, string auto)
        {
            if (auto == "update")
            {
                if (textvalue1.Text != "" && textvalue2.Text != "")
                {
                    textvalue1.Enabled = false;
                    textvalue1.BackColor = Color.LightGray;
                    textvalue2.Enabled = false;
                    textvalue2.BackColor = Color.LightGray;
                    textvalue3.Enabled = false;
                    textvalue3.BackColor = Color.LightGray;
                    Font font = new Font("Microsoft Sans Serif", 9.0f, FontStyle.Bold);
                    textvalue1.Font = font;
                    textvalue2.Font = font;
                    textvalue3.Font = font;
                }
            }
            else
            {
                textvalue1.Enabled = true;
                textvalue1.BackColor = Color.White;
                textvalue2.Enabled = true;
                textvalue2.BackColor = Color.White;
                textvalue3.Enabled = true;
                textvalue3.BackColor = Color.White;
                Font font = new Font("Microsoft Sans Serif", 9.0f);
                textvalue1.Font = font;
                textvalue2.Font = font;
                textvalue3.Font = font;

            }

        }

       

        private void CmbPageSize_SelectedIndexChanged_1(object sender, EventArgs e)
        {
            CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
            this.CurrentPageIndex = 1;
            Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
            if (this.TotalPage > 0)
            {
                TxtPageNo.Text = "1";
            }

            FillGrid("Fill");
            TxtPageNo_Validated("", e);
            TxtSLocationName.Focus();
            TxtSLocationCode.Clear();
            TxtSSchNo.Clear();
        }
        public void SubTotal()
        {

            Double ToTschQty = 0.00, Qty = 0.00;
            for (int i = 0; i < FlexGridSupSch.Rows.Count - 1; i++)
            {
                Qty = Convert.ToDouble(FlexGridSupSch[i + 1, 5]);
                ToTschQty = Qty + ToTschQty;
            }
            SchQty.Text = ToTschQty.ToString();
        }
       
        private void FlexGridSupSch_LeaveCell(object sender, EventArgs e)
        {
            Stringcheck();
            if (FlexGridSupSch.ColSel == 5)
            {
                for (int i = 0; i < FlexGridSupSch.Rows.Count - 1; i++)
                {
                    if (!string.IsNullOrEmpty(Convert.ToString((FlexGridSupSch[i + 1, 5]))))
                    {
                        Double schqty = Convert.ToDouble(FlexGridSupSch[i + 1, 5]);

                        Double ordqty = Convert.ToDouble(FlexGridSupSch[i + 1, 4]);

                        //if (ordqty != 0)
                        //{
                        //    if (schqty > ordqty)
                        //    {
                        //        MessageBox.Show("Schedule Quantity should not greater than Order Quantity", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Hand);
                        //        FlexGridSupSch[i + 1, 5] = "";
                        //        return;
                        //    }
                        //}
                        SubTotal();

                    }


                }
            }
        }

        private void label5_Click(object sender, EventArgs e)
        {

        }

        private void Monthcheck()
        {
            DataTable dt = new DataTable();
            if (Cmbmonth.Text != "Select")
            {

                if (Cmbmonth.Text == "Jan")
                {
                    Month = 01;
                }
                if (Cmbmonth.Text == "Feb")
                {
                    Month = 02;
                }
                if (Cmbmonth.Text == "Mar")
                {
                    Month = 03;
                }
                if (Cmbmonth.Text == "Apr")
                {
                    Month = 04;
                }
                if (Cmbmonth.Text == "May")
                {
                    Month = 05;
                }
                if (Cmbmonth.Text == "Jun")
                {
                    Month = 06;
                }
                if (Cmbmonth.Text == "Jul")
                {
                    Month = 07;
                }
                if (Cmbmonth.Text == "Aug")
                {
                    Month = 08;
                }
                if (Cmbmonth.Text == "Sep")
                {
                    Month = 09;
                }
                if (Cmbmonth.Text == "Oct")
                {
                    Month = 10;
                }
                if (Cmbmonth.Text == "Nov")
                {
                    Month = 11;
                }
                if (Cmbmonth.Text == "Dec")
                {
                    Month = 12;
                }

                //string PoDate = TxtSchDt.Text.Substring(0, 2);
                //int PoDateCon = Convert.ToInt32(PoDate);
                //int PoDateInt = Convert.ToInt32(PoDateCon + 1);

                //string date = PoDateInt + "/" + Month + "/" + TxtYr.Text;

                //DateTime D1 = Convert.ToDateTime(TxtSchDt.Text);
                //DateTime D2 = Convert.ToDateTime(date);

                //if (D1 > D2)
                //{
                //    MessageBox.Show("Month Should not lessthan Sch Month");
                //    Cmbmonth.SelectedIndex = 0;
                //    Cmbmonth.Focus();
                //    return;
                //}
            }
        }
        //private void filter()
        //{
        //    TxtSSchNo.ForeColor = Color.Gray;
        //    TxtSSchNo.Text = "Press F1 For Choose";
        //    this.TxtSSchNo.Leave += new System.EventHandler(this.TxtSSchNo_Leave);
        //    this.TxtSSchNo.Enter += new System.EventHandler(this.TxtSSchNo_Enter);
        //    TxtSLocationName.ForeColor = Color.Gray;
        //    TxtSLocationName.Text = "Press F1 For Choose";
        //    this.TxtSLocationName.Leave += new System.EventHandler(this.TxtSLocationName_Leave);
        //    this.TxtSLocationName.Enter += new System.EventHandler(this.TxtSLocationName_Enter);

        //}

        //private void TxtSLocationName_Enter(object sender, EventArgs e)
        //{
        //    if (TxtSSchNo.Text == "Press F1 For Choose")
        //    {
        //        TxtSLocationName.Text = "";
        //        TxtSLocationName.ForeColor = Color.Gray;
        //    }
        //}

        private void TxtSLocationName_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Slocation");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupSch");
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

        private void TxtSLocationName_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Slocation");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupSch");
                FrmV.ShowDialog(this);
            }
            e.Handled = true;
        }

        private void TxtSLocationName_Leave(object sender, EventArgs e)
        {
            if (TxtSLocationName.Text.Length == 0)
            {
                TxtSLocationName.Text = "Press F1 For Choose";
                TxtSLocationName.ForeColor = Color.Gray;

            }
        }

        private void TxtFrom_Enter(object sender, EventArgs e)
        {
            SW.CheckDate(TxtFrom, TxtTo);
        }

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.CheckDateKeypress(TxtFrom, e);
        }

        private void TxtFrom_Leave(object sender, EventArgs e)
        {
            SW.CheckDate(TxtFrom, TxtTo);
        }

        private void TxtTo_Enter(object sender, EventArgs e)
        {
            SW.CheckDate(TxtFrom, TxtTo);
        }

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.CheckDateKeypress(TxtTo, e);
        }

        private void TxtTo_Leave(object sender, EventArgs e)
        {
            if (TxtTo.Text != "")
            {
                if (SW.ValidateLeafYear(TxtTo) == false)
                {
                    SW.CheckDate(TxtFrom, TxtTo);
                }

                else
                {
                    MessageBox.Show("Invalidate Date");
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                }
            }
        }

        private void DTP3_Validated(object sender, EventArgs e)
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

        private void DTP3_ValueChanged(object sender, EventArgs e)
        {
            if (DTP3.Text != "")
            {
                TxtFrom.Text = Convert.ToDateTime(DTP3.Text).ToString("dd/MM/yyyy");
            }
        }

        private void DTP4_Validated(object sender, EventArgs e)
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

        private void DTP4_ValueChanged(object sender, EventArgs e)
        {
            if (DTP4.Text != "")
            {
                TxtTo.Text = Convert.ToDateTime(DTP4.Text).ToString("dd/MM/yyyy");
            }
        }

        private void TxtSLocationName_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Slocation");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupSch");
            FrmV.ShowDialog(this);
        }

        private void BtnGet_Click(object sender, EventArgs e)
        {
            Emt();
         
            FillGrid("Process");
            //sShow();
        }

        private void Emt()
        {
            if (TxtSSchNo.Text == "Press F1 For Choose")
            {
                TxtSSchNo.Text = "";
            }
            if (TxtSLocationName.Text == "Press F1 For Choose")
            {
                TxtSLocationName.Text = "";
            }
        }

        //private void sShow()
        //{
        //    if (TxtSSchNo.Text == "")
        //    {
        //        TxtSSchNo.ForeColor = Color.Gray;
        //        TxtSSchNo.Text = "Press F1 For Choose";
        //        this.TxtSSchNo.Leave += new System.EventHandler(this.TxtSSchNo_Leave);
        //        this.TxtSSchNo.Enter += new System.EventHandler(this.TxtSSchNo_Enter);
        //    }
        //    if (TxtSLocationName.Text == "")
        //    {
        //        TxtSLocationName.ForeColor = Color.Gray;
        //        TxtSLocationName.Text = "Press F1 For Choose";
        //        this.TxtSLocationName.Leave += new System.EventHandler(this.TxtSLocationName_Leave);
        //        this.TxtSLocationName.Enter += new System.EventHandler(this.TxtSLocationName_Enter);
        //    }
        //}

        private bool ChkInnerQty()
        {

            bool ChkQty = true;
            Stringcheck();
            DataTable DTMain = new DataTable();
            DataRow DRow1;

            try
            {
                DTMain.Columns.Add(new DataColumn("PoNo1", typeof(string)));
                DTMain.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DTMain.Columns.Add(new DataColumn("ScheduleQty", typeof(double)));

                for (int i = 0; i < FlexGridSupSch.Rows.Count - 1; i++)
                {
                    DRow1 = DTMain.NewRow();
                    if (Convert.ToDouble(FlexGridSupSch[i + 1, 5]) > 0)
                    {
                        DRow1["PoNo1"] = Convert.ToString(TxtPONo.Text);
                        DRow1["ItemCode"] = Convert.ToString(FlexGridSupSch[i + 1, 1]);
                        DRow1["ScheduleQty"] = Convert.ToDouble(FlexGridSupSch[i + 1, 5]);
                        DTMain.Rows.Add(DRow1);
                    }
                }

                if (DtData1.Rows.Count > 0)
                {
                    for (int i = 0; i < DTMain.Rows.Count; i++)
                    {
                        if (DTMain.Rows[i]["PoNo1"].ToString() != "" && DTMain.Rows[i]["ItemCode"].ToString() != "")
                        {
                            var Results = from row in DtData1.AsEnumerable()
                                          where ((row.Field<string>("PoNo") == DTMain.Rows[i]["PoNo1"].ToString()) && (row.Field<string>("ItemCode") == DTMain.Rows[i]["ItemCode"].ToString()))
                                          select row;
                            DataTable Found = new DataTable();
                            if (Results.Any())
                            {
                                Found = Results.CopyToDataTable();
                            }

                            if (Found.Rows.Count > 0)
                            {
                                var newSort = from row in DtData1.AsEnumerable()
                                              where ((row.Field<string>("PoNo") == DTMain.Rows[i]["PoNo1"].ToString()) && (row.Field<string>("ItemCode") == DTMain.Rows[i]["ItemCode"].ToString()))
                                              group row by new { PoNo = row.Field<string>("PoNo"), ItemCode = row.Field<string>("ItemCode") } into grp
                                              select new
                                              {
                                                  PoNo1 = grp.Key.PoNo,
                                                  ItemCode = grp.Key.ItemCode,
                                                  ScheduleQty = grp.Sum(r => r.Field<double>("ScheduleQty"))
                                              };


                                DataTable dt = new DataTable();
                                dt.Columns.Add("PoNo1", typeof(string));
                                dt.Columns.Add("ItemCode", typeof(string));
                                dt.Columns.Add("ScheduleQty", typeof(double));

                                foreach (var item in newSort)
                                {
                                    dt.Rows.Add(item.PoNo1, item.ItemCode, item.ScheduleQty);
                                }

                                if (DTMain.Rows[i]["ScheduleQty"].ToString() != dt.Rows[0]["ScheduleQty"].ToString())
                                {
                                    int k = i + 1;
                                    MessageBox.Show("Schedule qty is Mismatched in Row No : " + k + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    ChkQty = false;
                                    return false;
                                }

                            }
                            else
                            {
                                int k = i + 1;
                                MessageBox.Show("Schedule date and schedule qty should not be empty for Row No : " + k + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                ChkQty = false;
                                return false;
                            }
                        }
                       
                    }
                }
                DTMain.Rows.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show("" + ex + "");
            }
            return ChkQty;
        }

        //private void FlexGrdSSuppSch_MouseClick(object sender, MouseEventArgs e)
        //{
           
        //}

        private void GrdSchDt_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdSchDt);
        }

        private void textBox2_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox2);
        }

        private void textBox2_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumeric(textBox2, e);
        }

        private void FlexGridSupSch_SetupEditor(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
            FlexGridSupSch.Cols[8].Editor = this.textBox1;
            FlexGridSupSch.Cols[5].Editor = this.textBox2;
        }

        private void Stringcheck()
        {
            for (int i = 0; i < FlexGridSupSch.Rows.Count - 1; i++)
            {
                if (Convert.ToString(FlexGridSupSch[i + 1, 5]) == "")
                {
                    FlexGridSupSch[i + 1, 5] = "0.00";
                }
                if (Convert.ToString(FlexGridSupSch[i + 1, 9]) == "")
                {
                    FlexGridSupSch[i + 1, 9] = "0.00";
                }

            }
        }
        private void FlexGridSupSch_AfterEdit(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
            Stringcheck();
            if (e.Col == 5)   
            {
                CalculateAmount(e.Row);  
            }
        }
        private void CalculateAmount(int row)
        {
            if (FlexGridSupSch[row, 1] != null &&
                FlexGridSupSch[row, 5] != null &&
                FlexGridSupSch[row, 5].ToString() != "")
            {
                double Rate = Convert.ToDouble(
                    SW.SWGet_NameTwo("Rate", "tbl_posupplierdt",
                    "PoNO", TxtPONo.Text,
                    "Itemcode", Convert.ToString(FlexGridSupSch[row, 1]))
                );

                double ScheduleQty = Convert.ToDouble(FlexGridSupSch[row, 5]);

                double Amount = ScheduleQty * Rate;

                FlexGridSupSch[row, 9] = Math.Round(Amount, 2);

                if (ScheduleQty>0)
                {
                    FlexGridSupSch[row, 10] = Rate;
                }
                else
                {
                  FlexGridSupSch[row, 10] = "0.00";
                }
            }
        }


        private void TxtLocationCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void FlexGrdSSuppSch_AfterSort(object sender, C1.Win.C1FlexGrid.SortColEventArgs e)
        {
            SW.SWRowHeaderNocomp(FlexGrdSSuppSch);
            FlexGrdSSuppSch.Select(1, 1);
        }

        private void FlexGridSupSch_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (FlexGridSupSch.RowSel >= 1)
                {
                    if (FlexGridSupSch.MouseRow > 0)
                    {
                        if (FlexGridSupSch.ColSel == 1)
                        {
                            DataSet dt = new DataSet();
                            dt = BL.Purchasesettingscreenselectdt("SelectSuppF1", "");
                            int row1 = dt.Tables[0].Rows.Count;
                            if (row1 > 0)
                            {
                                if (Convert.ToInt32(dt.Tables[0].Rows[0]["SupplieritemF1"]) == 1)
                                {
                                    Callsearch("PONOItem");
                                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupSch");
                                    FrmV.Show(this);
                                }
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("" + ex + "");
            }
        }

        private void FlexGridSupSch_KeyPress(object sender, KeyPressEventArgs e)
        {
            int selectedRows = FlexGridSupSch.Row;
            if (FlexGridSupSch.ColSel == 1)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                     DataSet dt = new DataSet();
                            dt = BL.Purchasesettingscreenselectdt("SelectSuppF1", "");
                            int row1 = dt.Tables[0].Rows.Count;
                            if (row1 > 0)
                            {
                                if (Convert.ToInt32(dt.Tables[0].Rows[0]["SupplieritemF1"]) == 1)
                                {

                                    Callsearch("PONOItem");
                                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupSch");
                                    FrmV.ShowDialog(this);
                                }
                            }
                }
            }
        }

        private void FlexGridSupSch_LeaveEdit(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {

        }

        private void FlexGridSupSch_EnterCell(object sender, EventArgs e)
        {
            LblCustHelp2.Visible = true;
            LblCustRowIns.Visible = true;
            if (FlexGridSupSch.Rows.Count > 1)
            {
                LblCustDelRow.Visible = true;
            }
            else
            {
                LblCustDelRow.Visible = false;
            }
        }

        private void TxtItemCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("ItemSN");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupSch");
            FrmV.ShowDialog(this);
        }

        private void TxtItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("ItemSN");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupSch");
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

        private void TxtItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("ItemSN");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupSch");
                FrmV.ShowDialog(this);
            }
            e.Handled = true;
        }

        private void TextSupCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Ssupcod");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupSch");
            FrmV.ShowDialog(this);
        }

        private void TextSupCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Ssupcod");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupSch");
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

        private void TextSupCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Ssupcod");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupSch");
                FrmV.ShowDialog(this);
            }
            e.Handled = true;
        }

        private void Cmbmonth_Validated(object sender, EventArgs e)
        {
             //if (SW.ChkRepeatDataThree("Tbl_SupplierScheduleHd", "PONO", TxtPONo.Text, "ScheduleMonth", Cmbmonth.Text, "ScheduleYear", TxtYr.Text) == false)
             //{
             //    MessageBox.Show("PO already registered for this month");
             //}
        }

        private void CmbStatus_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Update")
            {
                if (CmbStatus.Text == "Approved")
                {
                    CmbStatus.BackColor = Color.Green;
                    CmbStatus.SelectedItem = false;
                }
                else if (CmbStatus.Text == "Not Approved")
                {
                    CmbStatus.BackColor = Color.OrangeRed;
                }
                else if (CmbStatus.Text == "Pending")
                {
                    CmbStatus.BackColor = Color.Red;
                }
            }
        }

        private void CmbStatus_Leave(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Update")
            {
                if (CmbStatus.Text == "Approved")
                {
                    CmbStatus.BackColor = Color.Green;
                    CmbStatus.SelectedItem = false;
                }
                else if (CmbStatus.Text == "Not Approved")
                {
                    CmbStatus.BackColor = Color.OrangeRed;
                }
                else if (CmbStatus.Text == "Pending")
                {
                    CmbStatus.BackColor = Color.Red;
                }
            }
        }

        private void CmbStatus_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbStatus_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbStatus_BackColorChanged(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Update")
            {
                if (CmbStatus.Text == "Approved")
                {
                    CmbStatus.BackColor = Color.Green;
                    CmbStatus.SelectedItem = false;
                }
                else if (CmbStatus.Text == "Not Approved")
                {
                    CmbStatus.BackColor = Color.OrangeRed;
                }
                else if (CmbStatus.Text == "Pending")
                {
                    CmbStatus.BackColor = Color.Red;
                }
            }
        }

        private void Cmbmonth_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (Cmbmonth.Text != "Select")
            {
                int month = Cmbmonth.SelectedIndex;
                int Year;
                if (TxtYr.Text != "")
                {
                    Year = Convert.ToInt32(TxtYr.Text);
                }
                else
                {
                    MessageBox.Show ("Input Year");
                    return;
                      
                }
                DateTime startOfMonth = new DateTime(Year, Int32.Parse(checkdate()), 1);
                DateTime endOfMonth = new DateTime(Year, Int32.Parse(checkdate()), DateTime.DaysInMonth(Year, Int32.Parse(checkdate())));
                DTPFrom.Text = Convert.ToDateTime(startOfMonth).ToString("dd/MM/yyyy");
                DTPTo.Text = Convert.ToDateTime(endOfMonth).ToString("dd/MM/yyyy");
                if (DTPTo.Text != "")
                {
                    if (Convert.ToDateTime(DTPTo.Text) > Convert.ToDateTime(SW.SWGet_Name("Valid", "ViwSupPoAmd", "PoNo", TxtPONo.Text)))
                    {
                        DTPTo.Text = Convert.ToDateTime(SW.SWGet_Name("Valid", "ViwSupPoAmd", "PoNo", TxtPONo.Text)).ToString("dd/MM/yyyy");
                        MessageBox.Show(" PO Valid date Greater than Schedule date :" + Convert.ToDateTime(SW.SWGet_Name("Valid", "ViwSupPoAmd", "PoNo", TxtPONo.Text)).ToString("dd/MM/yyyy"), SW.strCompanyName);
                        return;
                    }
                }
            }
        }
        private string checkdate()
        {

            string sMonth = Cmbmonth.Text;
            string MonthNo = "";
            switch (sMonth)
            {
                case "Jan":
                    MonthNo = "01";
                    break;
                case "Feb":
                    MonthNo = "02";
                    break;
                case "Mar":
                    MonthNo = "03";
                    break;
                case "Apr":
                    MonthNo = "04";
                    break;
                case "May":
                    MonthNo = "05";
                    break;
                case "Jun":
                    MonthNo = "06";
                    break;
                case "Jul":
                    MonthNo = "07";
                    break;
                case "Aug":
                    MonthNo = "08";
                    break;
                case "Sep":
                    MonthNo = "09";
                    break;
                case "Oct":
                    MonthNo = "10";
                    break;
                case "Nov":
                    MonthNo = "11";
                    break;
                case "Dec":
                    MonthNo = "12";
                    break;
            }
            return MonthNo;

        }

        private void DTPTo_ValueChanged(object sender, EventArgs e)
        {

        }

        private void TxtScheduleMonth_DoubleClick(object sender, EventArgs e)
        {

            Callsearch("SCheduleMonth");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupSch");
            FrmV.ShowDialog(this);
        }

        private void TxtScheduleMonth_KeyDown(object sender, KeyEventArgs e)
        {

            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SCheduleMonth");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupSch");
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

        private void TxtScheduleMonth_KeyPress(object sender, KeyPressEventArgs e)
        {

            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("SCheduleMonth");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupSch");
                FrmV.ShowDialog(this);
            }
            e.Handled = true;
        }

      
    }
               
}