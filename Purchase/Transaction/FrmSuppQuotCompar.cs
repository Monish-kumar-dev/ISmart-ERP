using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class FrmSuppQuotCompar : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();
        String StrAction, ErrorResult;
        DataTable DtData1 = new DataTable();
        DataTable DtData = new DataTable();
        DataTable DtAllocate = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        DataTable DtInsert = new DataTable();
        private int CurrentPageIndex = 1;
        private int TotalPage = 0; 
        int IncNo;
        SqlConnection con;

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

        public FrmSuppQuotCompar()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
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

        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                IncNo = SW.SWGetMaxCode("Tbl_SupplierQuotCompHd", "IncNo", "LocationCode", "AccountYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                TxtEntryNo.Text = Convert.ToString(string.Format("{0:D5}", IncNo));
                TxtEntryDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                TxtEntryDate.ReadOnly = true;
                TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
            }
        }

        private void InsertTable(string FlagType)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                StrAction = "Save";
                CodeGen();
            }

            DataTable DtInsert = new DataTable();
            string com = TxtLocationCode.Text + TxtEntryNo.Text + '/' + TxtAccYear.Text;
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("Specification", typeof(string)));
            DtData.Columns.Add(new DataColumn("Qty", typeof(string)));
            DtData.Columns.Add(new DataColumn("SuppCode1", typeof(string)));
            DtData.Columns.Add(new DataColumn("Supp1Make", typeof(string)));
            DtData.Columns.Add(new DataColumn("Supp1Rate", typeof(string)));
            DtData.Columns.Add(new DataColumn("SuppCode2", typeof(string)));
            DtData.Columns.Add(new DataColumn("Supp2Make", typeof(string)));
            DtData.Columns.Add(new DataColumn("Supp2Rate", typeof(string)));
            DtData.Columns.Add(new DataColumn("Supp3Code", typeof(string)));
            DtData.Columns.Add(new DataColumn("Supp3Make", typeof(string)));
            DtData.Columns.Add(new DataColumn("Supp3Rate", typeof(string)));
            DtData.Columns.Add(new DataColumn("AccSupplier", typeof(string)));
            DtData.Columns.Add(new DataColumn("Status", typeof(string)));
            DtData.Columns.Add(new DataColumn("LastSupplier", typeof(string)));
            DtData.Columns.Add(new DataColumn("LastRate", typeof(string)));
            DtData.Columns.Add(new DataColumn("Quotation1", typeof(string)));
            DtData.Columns.Add(new DataColumn("Quotation2", typeof(string)));
            DtData.Columns.Add(new DataColumn("Quotation3", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));
       

            for (int i = 0; i < GrdflxSuppQuotComp.Rows.Count-2; i++)
            {
                DRow = DtData.NewRow();
                DRow["EntryNo"] = Convert.ToString(com);
                DRow["ItemCode"] = Convert.ToString(GrdflxSuppQuotComp[i + 1, 1]);
                DRow["Specification"] = Convert.ToString(GrdflxSuppQuotComp[i + 1, 3]);
                DRow["Qty"] = Convert.ToString(GrdflxSuppQuotComp[i + 1, 4]);
                DRow["SuppCode1"] = Convert.ToString(GrdflxSuppQuotComp[i + 1, 5]);
                DRow["Supp1Make"] = Convert.ToString(GrdflxSuppQuotComp[i + 1, 7]);
                DRow["Supp1Rate"] = Convert.ToString(GrdflxSuppQuotComp[i + 1, 8]);
                DRow["SuppCode2"] = Convert.ToString(GrdflxSuppQuotComp[i + 1, 9]);
                DRow["Supp2Make"] = Convert.ToString(GrdflxSuppQuotComp[i + 1, 11]);
                DRow["Supp2Rate"] = Convert.ToString(GrdflxSuppQuotComp[i + 1, 12]);
                DRow["Supp3Code"] = Convert.ToString(GrdflxSuppQuotComp[i + 1, 13]);
                DRow["Supp3Make"] = Convert.ToString(GrdflxSuppQuotComp[i + 1, 15]);
                DRow["Supp3Rate"] = Convert.ToString(GrdflxSuppQuotComp[i + 1, 16]);
                DRow["AccSupplier"] = Convert.ToString(GrdflxSuppQuotComp[i + 1, 18]);
                DRow["Status"] = Convert.ToString(GrdflxSuppQuotComp[i + 1, 19]);
                DRow["LastSupplier"] = Convert.ToString(GrdflxSuppQuotComp[i + 1, 20]);
                DRow["LastRate"] = Convert.ToString(GrdflxSuppQuotComp[i + 1, 21]);
                DRow["Quotation1"] = Convert.ToString(GrdflxSuppQuotComp[i + 1, 22]);
                DRow["Quotation2"] = Convert.ToString(GrdflxSuppQuotComp[i + 1, 23]);
                DRow["Quotation3"] = Convert.ToString(GrdflxSuppQuotComp[i + 1, 24]);
                DRow["SINO"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }
            DtInsert = BL.SupplierQuotion(com.ToString(),TxtEntryDate.Text, TxtLocationCode.Text, DtAllocate, IncNo, FlagType, TxtPurIndNo.Text,TxtAccYear.Text,"","","","",
                TxtPrepByCode.Text, TxtverifiCode.Text, TxtappCode.Text, "", "", (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), SWOT_MFG.MdlAuto.StrUserName);
            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error")
            {
                MessageBox.Show("Entry No" + " " + com + " " + "" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                GrdflxSuppQuotComp.Rows.Count = 1;
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Purchase", "Quotation Comparison");
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                CodeGen();
                GrdflxSuppQuotComp.Focus();
                FillGrid();
                TxtEntryNo.Clear();
                TxtAccYear.Clear();
                TxtEntryDate.Clear();
                TxtLocationCode.Enabled = true;
                TxtLocationCode.BackColor = Color.White;
                TxtLocationCode.Focus();
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {

                case "Location":
                    SW.SWComSearch("PurchaseCallSearch", "SUPPQUOTCOMPARLOCATION", "Location",MdlAuto.StrUserName, "", "", "", "", "", "", "", "");
                    break;

                case "Prepared":
                    SW.SWComSearch("PurchaseCallSearch", "SUPPQUOTCOMPARPREPARED", "Prepared", "", "", "", "", "", "", "", "", "");
                    break;

                case "Verified":
                    SW.SWComSearch("PurchaseCallSearch", "SUPPQUOTCOMPARVERIFIED", "Verified", "", "", "", "", "", "", "", "", "");
                    break;

                case "Approved":
                    SW.SWComSearch("PurchaseCallSearch", "SUPPQUOTCOMPARAPPROVED", "Approved", "", "", "", "", "", "", "", "", "");
                    break;

                case "SupQuotComp":
                    SW.SWComSearch("PurchaseCallSearch", "SUPPQUOTCOMPARSUPQUOTCOMP", "SupQuotComp", "", "", "", "", "", "", "", "", "");
                    break;

                case "PurInd":
                    SW.SWComSearch("PurchaseCallSearch", "SUPPQUOTCOMPARPURIND", "PurInd", "", "", "", "", "", "", "", "", "");
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "SupQuotComp":
                    TxtSEntNo.Text = FrmViewNew.listvar;
                    break;

                case "Location":
                    TxtLocationCode.Text = FrmViewNew.listvar;
                    TxtLocationName.Text = FrmViewNew.ListSubVar;
                    break;

                case "Prepared":
                    TxtPrepByCode.Text = FrmViewNew.listvar;
                    TxtPreBy.Text = FrmViewNew.ListSubVar;
                    break;

                case "Verified":
                    TxtverifiCode.Text = FrmViewNew.listvar;
                    TxtVeriBy.Text = FrmViewNew.ListSubVar;

                    break;

                case "Approved":
                    TxtappCode.Text = FrmViewNew.listvar;
                    TxtAppBy.Text = FrmViewNew.ListSubVar;
                    break;

                case "PurInd":
                    TxtPurIndNo.Text = FrmViewNew.listvar;
                    break;
            }
        }

        public void DisplayHeaderTable(String FlagType, String RequestNo)
        {
            DataTable Dt = new DataTable();
            Dt = BL.SupplierQuotionSelect1(RequestNo, TxtLocationCode.Text, "", "SelectHd", "", "", "");
            TxtLocationCode.Text = Dt.Rows[0]["LocationCode"].ToString();
            TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
            TxtPrepByCode.Text = Dt.Rows[0]["PreparedBy"].ToString();
            TxtPreBy.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TxtPrepByCode.Text);
            TxtverifiCode.Text = Dt.Rows[0]["VerifiedBy"].ToString();
            TxtVeriBy.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TxtverifiCode.Text);
            TxtappCode.Text = Dt.Rows[0]["ApprovedBy"].ToString();
            TxtAppBy.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TxtappCode.Text);
            TxtAccYear.Text = Dt.Rows[0]["AccountYear"].ToString();
            TxtPurIndNo.Text = Dt.Rows[0]["PurchaseIndentNo"].ToString();
        }

        public void DisplayDtTable(String FlagType, String RequestNo)
        {
            SqlConnection con;
            con = SW.SwotConnection();
            DataTable Dt = new DataTable();
            Dt = BL.SupplierQuotionSelect1(RequestNo, TxtLocationCode.Text, "", "SelectDt","","","");
            GrdflxSuppQuotComp.Rows.Count = 1;
            if (Dt.Rows.Count > 0)
            {
                for (int i = 0; i < Dt.Rows.Count; i++)
                {
                    GrdflxSuppQuotComp.Rows.Add();
                    GrdflxSuppQuotComp[i + 1, 1] = Dt.Rows[i]["ItemCode"].ToString();
                    GrdflxSuppQuotComp[i + 1, 2] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", Dt.Rows[i]["ItemCode"].ToString());
                    GrdflxSuppQuotComp[i + 1, 3] = Dt.Rows[i]["Specification"].ToString();
                    GrdflxSuppQuotComp[i + 1, 4] = Dt.Rows[i]["Qty"].ToString();
                    GrdflxSuppQuotComp[i + 1, 5] = Dt.Rows[i]["SuppCode1"].ToString();
                    GrdflxSuppQuotComp[i + 1, 6] = SW.SWGet_Name("PartyName", "Tbl_VendorHd", "PartyCode", Dt.Rows[i]["SuppCode1"].ToString());
                    GrdflxSuppQuotComp[i + 1, 7] = Dt.Rows[i]["Supp1Make"].ToString();
                    GrdflxSuppQuotComp[i + 1, 8] = Dt.Rows[i]["Supp1Rate"].ToString();
                    GrdflxSuppQuotComp[i + 1, 9] = Dt.Rows[i]["SuppCode2"].ToString();
                    GrdflxSuppQuotComp[i + 1, 10] = SW.SWGet_Name("PartyName", "Tbl_VendorHd", "PartyCode", Dt.Rows[i]["SuppCode2"].ToString());
                    GrdflxSuppQuotComp[i + 1, 11] = Dt.Rows[i]["Supp2Make"].ToString();
                    GrdflxSuppQuotComp[i + 1, 12] = Dt.Rows[i]["Supp2Rate"].ToString();
                    GrdflxSuppQuotComp[i + 1, 13] = Dt.Rows[i]["Supp3Code"].ToString();
                    GrdflxSuppQuotComp[i + 1, 14] = SW.SWGet_Name("PartyName", "Tbl_VendorHd", "PartyCode", Dt.Rows[i]["Supp3Code"].ToString());
                    GrdflxSuppQuotComp[i + 1, 15] = Dt.Rows[i]["Supp3Make"].ToString();
                    GrdflxSuppQuotComp[i + 1, 16] = Dt.Rows[i]["Supp3Rate"].ToString();
                    GrdflxSuppQuotComp[i + 1, 18] = Dt.Rows[i]["AccSupplier"].ToString();
                    GrdflxSuppQuotComp[i + 1, 19] = Dt.Rows[i]["Status"].ToString();
                    GrdflxSuppQuotComp[i + 1, 20] = Dt.Rows[i]["LastSupplier"].ToString();
                    GrdflxSuppQuotComp[i + 1, 21] = Dt.Rows[i]["LastRate"].ToString();
                    GrdflxSuppQuotComp[i + 1, 22] = Dt.Rows[i]["Quotation1"].ToString();
                    GrdflxSuppQuotComp[i + 1, 23] = Dt.Rows[i]["Quotation2"].ToString();
                    GrdflxSuppQuotComp[i + 1, 24] = Dt.Rows[i]["Quotation3"].ToString();
                    GrdflxSuppQuotComp[i + 1, 17] = "Click";
                }
                SW.SWRowHeaderNocomp(GrdflxSuppQuotComp);
            }
        }

        private void FrmGenMatReq_Load(object sender, EventArgs e)
        {
            SW.SWRowHeaderNocomp(GrdSSupQuoComp);
            SW.SWRowHeaderNocomp(GrdflxSuppQuotComp);
            SW.SetFunctionalrights("Purchase", "Quotation Comparison");
            SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            if (Convert.ToDouble(GrdSSupQuoComp.Rows.Count) > 1)
            {
                CmbPageSize.SelectedIndex = 0;
                this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
            }
            GrdflxSuppQuotComp.Rows.Count = 1;
            TxtLocationCode.Focus();
           // FillGrid();
            
            GrdflxSuppQuotComp[1, 17] = "Click";
        }






        private void FillMainGrid()
        {
            SqlConnection con;
            con = SW.SwotConnection();
            DataTable Dt = new DataTable();
            Dt = BL.SupplierQuotionSelect1(TxtPurIndNo.Text, "", "", "ItemCode","","","");
            GrdflxSuppQuotComp.Rows.Count = 1;
            if (Dt.Rows.Count > 1)
            {               
                GrdflxSuppQuotComp.Rows.Add();
                GrdflxSuppQuotComp[1, 1] = Dt.Rows[0]["ItemCode"].ToString();
                GrdflxSuppQuotComp[1, 2] = Dt.Rows[0]["ItemName"].ToString();
                GrdflxSuppQuotComp[1, 4] = Dt.Rows[0]["Qty"].ToString();
                GrdflxSuppQuotComp[1, 5] = Dt.Rows[0]["SupplierCode"].ToString();
                GrdflxSuppQuotComp[1, 6] = Dt.Rows[0]["SuppName"].ToString();
                GrdflxSuppQuotComp[1, 8] = Dt.Rows[0]["Rate"].ToString();
                GrdflxSuppQuotComp[1, 17] = "Click";

                String ss = Convert.ToString(GrdflxSuppQuotComp[1, 5]);
                if (Convert.ToString(Dt.Rows[1]["SupplierCode"]) == ss)
                {
                    GrdflxSuppQuotComp.Rows.Add();
                    GrdflxSuppQuotComp[2, 1] = Dt.Rows[1]["ItemCode"].ToString();
                    GrdflxSuppQuotComp[2, 2] = Dt.Rows[1]["ItemName"].ToString();
                    GrdflxSuppQuotComp[2, 4] = Dt.Rows[1]["Qty"].ToString();
                    GrdflxSuppQuotComp[2, 5] = Dt.Rows[1]["SupplierCode"].ToString();
                    GrdflxSuppQuotComp[2, 6] = Dt.Rows[1]["SuppName"].ToString();
                    GrdflxSuppQuotComp[2, 8] = Dt.Rows[1]["Rate"].ToString();
                    GrdflxSuppQuotComp[2, 17] = "Click";
                    SW.SWRowHeaderNocomp(GrdflxSuppQuotComp);
                }
                 ss = Convert.ToString(GrdflxSuppQuotComp[1, 5]);
                 if (Dt.Rows.Count > 2)
                 {
                     if (Convert.ToString(Dt.Rows[2]["SupplierCode"]) == ss)
                     {
                         GrdflxSuppQuotComp.Rows.Add();
                         GrdflxSuppQuotComp[3, 1] = Dt.Rows[2]["ItemCode"].ToString();
                         GrdflxSuppQuotComp[3, 2] = Dt.Rows[2]["ItemName"].ToString();
                         GrdflxSuppQuotComp[3, 4] = Dt.Rows[2]["Qty"].ToString();
                         GrdflxSuppQuotComp[3, 5] = Dt.Rows[2]["SupplierCode"].ToString();
                         GrdflxSuppQuotComp[3, 6] = Dt.Rows[2]["SuppName"].ToString();
                         GrdflxSuppQuotComp[3, 8] = Dt.Rows[2]["Rate"].ToString();
                         GrdflxSuppQuotComp[3, 17] = "Click";
                         SW.SWRowHeaderNocomp(GrdflxSuppQuotComp);
                     }
                 }

                SW.SWRowHeaderNocomp(GrdflxSuppQuotComp);
            }
            if (Dt.Rows.Count > 2)
            {

               
                String tt = Convert.ToString(GrdflxSuppQuotComp[2, 1]);
                if (Convert.ToString(Dt.Rows[2]["ItemCode"]) == tt)
                {
                    GrdflxSuppQuotComp[1, 9] = Dt.Rows[2]["SupplierCode"].ToString();
                    GrdflxSuppQuotComp[1, 10] = Dt.Rows[2]["SuppName"].ToString();
                    GrdflxSuppQuotComp[1, 12] = Dt.Rows[2]["Rate"].ToString();
                    GrdflxSuppQuotComp[1, 17] = "Click";
                }
                if (Convert.ToString(Dt.Rows[1]["ItemCode"]) == Convert.ToString(GrdflxSuppQuotComp[1, 1]))
                {
                    GrdflxSuppQuotComp[2, 9] = Dt.Rows[1]["SupplierCode"].ToString();
                    GrdflxSuppQuotComp[2, 10] = Dt.Rows[1]["SuppName"].ToString();
                    GrdflxSuppQuotComp[2, 12] = Dt.Rows[1]["Rate"].ToString();
                    GrdflxSuppQuotComp[2, 17] = "Click";
                }
                //if (Convert.ToString(Dt.Rows[3]["ItemCode"]) == tt)
                //{
                //    GrdflxSuppQuotComp[3, 9] = Dt.Rows[2]["SupplierCode"].ToString();
                //    GrdflxSuppQuotComp[3, 10] = Dt.Rows[2]["SuppName"].ToString();
                //    GrdflxSuppQuotComp[3, 12] = Dt.Rows[2]["Rate"].ToString();
                //    GrdflxSuppQuotComp[3, 17] = "Click";
                //}
                SW.SWRowHeaderNocomp(GrdflxSuppQuotComp);
            }
            if (Dt.Rows.Count >2)
            {
                if (Convert.ToString(Dt.Rows[2]["ItemCode"]) == Convert.ToString(GrdflxSuppQuotComp[2, 1]))
                {
                    GrdflxSuppQuotComp[2, 13] = Dt.Rows[2]["SupplierCode"].ToString();
                    GrdflxSuppQuotComp[2, 14] = Dt.Rows[2]["SuppName"].ToString();
                    GrdflxSuppQuotComp[2, 16] = Dt.Rows[2]["Rate"].ToString();
                    GrdflxSuppQuotComp[2, 17] = "Click";
                }
                //     if (Convert.ToString(Dt.Rows[1]["ItemCode"]) == Convert.ToString(GrdflxSuppQuotComp[1, 1]))
                //{

                //        GrdflxSuppQuotComp[2, 13] = Dt.Rows[1]["SupplierCode"].ToString();
                //        GrdflxSuppQuotComp[2, 14] = Dt.Rows[1]["SuppName"].ToString();
                //        GrdflxSuppQuotComp[2, 16] = Dt.Rows[1]["Rate"].ToString();
                //        GrdflxSuppQuotComp[2, 17] = "Click";
                //}
                // if (Convert.ToString(Dt.Rows[2]["ItemCode"]) == Convert.ToString(GrdflxSuppQuotComp[1, 1]))
                //{
                //    GrdflxSuppQuotComp[3, 13] = Dt.Rows[2]["SupplierCode"].ToString();
                //    GrdflxSuppQuotComp[3, 14] = Dt.Rows[2]["SuppName"].ToString();
                //    GrdflxSuppQuotComp[3, 16] = Dt.Rows[2]["Rate"].ToString();
                //    GrdflxSuppQuotComp[3, 17] = "Click";
                //}
                
                SW.SWRowHeaderNocomp(GrdflxSuppQuotComp);
            }
               
            int l = 0;
            con = SW.SwotConnection();
            DataTable ds1 = new DataTable();
            ds1 = BL.SupplierQuotionSelect1("", TxtLocationCode.Text, Convert.ToString(GrdflxSuppQuotComp[l , 1]), "LastPO","","","");
            if (ds1.Rows.Count > 1)
            {
                {
                    GrdflxSuppQuotComp[l , 20] = ds1.Rows[l]["PartyName"].ToString();
                    GrdflxSuppQuotComp[l , 21] = ds1.Rows[l]["Rate"].ToString();
                    GrdflxSuppQuotComp[l , 22] = ds1.Rows[l]["QuotationNo"].ToString();
                    GrdflxSuppQuotComp[l , 17] = "Click";
                }
            }
            SW.SWRowHeaderNocomp(GrdflxSuppQuotComp);
        }





        private void FillMainGrid1()
        
        
        {


            SqlConnection con;
            con = SW.SwotConnection();
            DataTable Dt = new DataTable();
            Dt = BL.SupplierQuotionSelect1(TxtPurIndNo.Text, "", "", "ItemCode", "", "", "");
            if (Dt.Rows.Count > 0)
            {
                //for (int i = 0; i < ds.Tables[0].Rows.Count; i++)
                //{


                GrdflxSuppQuotComp.Rows.Count = 1;
                if (Dt.Rows.Count > 1)
                {
                    GrdflxSuppQuotComp.Rows.Add();
                    GrdflxSuppQuotComp[1, 1] = Dt.Rows[0]["ItemCode"].ToString();
                    string item = Dt.Rows[0]["ItemCode"].ToString();
                    GrdflxSuppQuotComp[1, 2] = Dt.Rows[0]["ItemName"].ToString();
                    GrdflxSuppQuotComp[1, 4] = Dt.Rows[0]["Qty"].ToString();
                    GrdflxSuppQuotComp[1, 5] = Dt.Rows[0]["SupplierCode"].ToString();
                    GrdflxSuppQuotComp[1, 6] = Dt.Rows[0]["SuppName"].ToString();
                    GrdflxSuppQuotComp[1, 8] = Dt.Rows[0]["Rate"].ToString();
                    
                    GrdflxSuppQuotComp[1, 17] = "Click";


                    //while (i <= ds.Tables[0].Rows.Count - 1)
                    //{
                    //    GrdSupQuotComp.Rows.Add();
                    //    GrdSupQuotComp.Rows[i].Cells[0].Value = Dt.Rows[i]["ItemCode"].ToString();
                    //    GrdSupQuotComp.Rows[i].Cells[1].Value = Dt.Rows[i]["ItemName"].ToString();
                    //    GrdSupQuotComp.Rows[i].Cells[3].Value = Dt.Rows[i]["Qty"].ToString();
                    //    GrdSupQuotComp.Rows[i].Cells[4].Value = Dt.Rows[i]["SupplierCode"].ToString();
                    //    GrdSupQuotComp.Rows[i].Cells[5].Value = Dt.Rows[i]["SuppName"].ToString();
                    //    GrdSupQuotComp.Rows[i].Cells[7].Value = Dt.Rows[i]["Rate"].ToString();

                } //}
                    //}
                }
                //int k = 0;
                int k = 1;
                for (int i = 0; i < Dt.Rows.Count; i++)
                {
                    if (Convert.ToString(Dt.Rows[i]["SupplierCode"]) == Convert.ToString(GrdflxSuppQuotComp[k, 5]))
                    {
                        if (Dt.Rows.Count > 1)
                        {
                            //for (int i = 0; i < Dt.Rows.Count; i++)
                            //{
                            GrdflxSuppQuotComp.Rows.Add();
                            GrdflxSuppQuotComp[i+1 , 1] = Dt.Rows[i]["ItemCode"].ToString();
                            GrdflxSuppQuotComp[i +1, 2] = Dt.Rows[i]["ItemName"].ToString();
                            GrdflxSuppQuotComp[i+1 , 4] = Dt.Rows[i]["Qty"].ToString();
                            GrdflxSuppQuotComp[i +1, 5] = Dt.Rows[i]["SupplierCode"].ToString();
                            GrdflxSuppQuotComp[i+1 , 6] = Dt.Rows[i]["SuppName"].ToString();
                            GrdflxSuppQuotComp[i +1, 8] = Dt.Rows[i]["Rate"].ToString();
                            //}
                        }




                    }
                    else
                    {



                        if (i == 1)
                        {
                            int m = 1;
                            if (Convert.ToString(Dt.Rows[i]["ItemCode"]) == Convert.ToString(GrdflxSuppQuotComp[m, 1]))
                            {
                                if (Dt.Rows.Count >= 0)
                                {

                                    GrdflxSuppQuotComp[m, 9] = Dt.Rows[i]["SupplierCode"].ToString();
                                    GrdflxSuppQuotComp[m, 10] = Dt.Rows[i]["SuppName"].ToString();
                                    GrdflxSuppQuotComp[m, 12] = Dt.Rows[i]["Rate"].ToString();
                                }
                                else
                                {
                                    if (Dt.Rows.Count >= 0)
                                    {
                                        GrdflxSuppQuotComp[m + 1, 9] = Dt.Rows[i]["SupplierCode"].ToString();
                                        GrdflxSuppQuotComp[m + 1, 10] = Dt.Rows[i]["SuppName"].ToString();
                                        GrdflxSuppQuotComp[m + 1, 12] = Dt.Rows[i]["Rate"].ToString();
                                    }
                                }
                            }
                        }
                        if (i == 2)
                        {
                            int n = 1;
                            if (Convert.ToString(Dt.Rows[i]["ItemCode"]) == Convert.ToString(GrdflxSuppQuotComp[n, 1]))
                            {
                                if (Dt.Rows.Count >= 0)
                                {
                                    GrdflxSuppQuotComp[n, 13] = Dt.Rows[i]["SupplierCode"].ToString();
                                    GrdflxSuppQuotComp[n, 14] = Dt.Rows[i]["SuppName"].ToString();
                                    GrdflxSuppQuotComp[n, 16] = Dt.Rows[i]["Rate"].ToString();
                                }
                                else
                                {
                                    GrdflxSuppQuotComp[n, 13] = Dt.Rows[i]["SupplierCode"].ToString();
                                    GrdflxSuppQuotComp[n, 14] = Dt.Rows[i]["SuppName"].ToString();
                                    GrdflxSuppQuotComp[n, 16] = Dt.Rows[i]["Rate"].ToString();
                                }
                            }
                        }

                    }
                    //k++;
                }


                int l = 1;
                con = SW.SwotConnection();
                DataTable ds1 = new DataTable();
                ds1 = BL.SupplierQuotionSelect1("", TxtLocationCode.Text, Convert.ToString(GrdflxSuppQuotComp[l, 1]), "LastPO", "", "", "");
                if (ds1.Rows.Count > 0)
                {

                    //while (i <= ds1.Tables[0].Rows.Count - 1)
                    {
                        //GrdSupQuotComp.Rows.Add();

                        GrdflxSuppQuotComp[l, 20] = ds1.Rows[l]["PartyName"].ToString();
                        GrdflxSuppQuotComp[l, 21] = ds1.Rows[l]["Rate"].ToString();
                        GrdflxSuppQuotComp[l, 22] = ds1.Rows[l]["QuotationNo"].ToString();
                        GrdflxSuppQuotComp[l, 17] = "Click";
                    }
                }
            }





        private void Fill()
        {


            SqlConnection con;
            con = SW.SwotConnection();
            DataTable Dt = new DataTable();
            Dt = BL.SupplierQuotionSelect1(TxtPurIndNo.Text, "", "", "Item", "", "", "");
            if (Dt.Rows.Count > 0)
            {
                for (int i = 0; i < Dt.Rows.Count; i++)
                {


                    // 
                    //if (Dt.Rows.Count > 1)
                    //{
                    GrdflxSuppQuotComp.Rows.Add();
                    GrdflxSuppQuotComp[i + 1, 1] = Dt.Rows[i]["ItemCode"].ToString();
                    string item = Dt.Rows[0]["ItemCode"].ToString();
                    GrdflxSuppQuotComp[i + 1, 2] = Dt.Rows[i]["ItemName"].ToString();
                    GrdflxSuppQuotComp[i + 1, 4] = Dt.Rows[i]["Qty"].ToString();

                    // GrdflxSuppQuotComp[1, 8] = Dt.Rows[0]["Rate"].ToString();

                    GrdflxSuppQuotComp[i + 1, 17] = "Click";

                

                    DataTable Dt1 = new DataTable();
                   
                    Dt1 = BL.SupplierQuotionSelect1(TxtPurIndNo.Text, "", Convert.ToString(Dt.Rows[i]["ItemCode"].ToString()), "supp", "", "", "");
                
                    int x = 1, y = 2, z = 4;
                    if (Dt1.Rows.Count > 0)
                    {
                        for (int j = 0; j < Dt1.Rows.Count; j++)
                        {
                            
                            GrdflxSuppQuotComp[i + 1, x + 4] = Dt1.Rows[j]["SupplierCode"].ToString();
                            string item1 = Dt1.Rows[j]["SupplierCode"].ToString();
                            GrdflxSuppQuotComp[i + 1, y + 4] = Dt1.Rows[j]["SuppName"].ToString();
                            GrdflxSuppQuotComp[i + 1, z + 4] = Dt1.Rows[j]["Rate"].ToString();

                            x = x + 4;
                            y = y + 4;
                            z = z + 4;

                        }


                    }
                   
                }
               
            }
            
        }










        private void FillInner()
        {
            SqlConnection con;
            con = SW.SwotConnection();
            DataTable Dt = new DataTable();
          
                int SelectedRow =  GrdflxSuppQuotComp.Row;

                Dt = BL.SupplierQuotionSelect1(TxtPurIndNo.Text, Convert.ToString(GrdflxSuppQuotComp[SelectedRow, 1]).ToString(), Convert.ToString(GrdflxSuppQuotComp[SelectedRow, 5]).ToString(), "FillInner", "", "", "");
                if (Dt.Rows.Count > 0)
                {
                   
                            TxtPrice1.Text = Dt.Rows[0]["Price"].ToString();
                            TxtPack1.Text = Dt.Rows[0]["Packing"].ToString();
                            TxtSalesTax1.Text = Dt.Rows[0]["SalesTax"].ToString();
                            TxtForward1.Text = Dt.Rows[0]["Forwarding"].ToString();
                            TxtEd1.Text = Dt.Rows[0]["ED"].ToString();
                            TxtDelivery1.Text = Dt.Rows[0]["Delivery"].ToString();
                            TxtInsurance1.Text = Dt.Rows[0]["Insurance"].ToString();
                            TxtPayment1.Text = Dt.Rows[0]["Payment"].ToString();
                      
                }


                Dt = BL.SupplierQuotionSelect1(TxtPurIndNo.Text, Convert.ToString(GrdflxSuppQuotComp[SelectedRow, 1]).ToString(), Convert.ToString(GrdflxSuppQuotComp[SelectedRow, 9]).ToString(), "FillInner", "", "", "");
                if (Dt.Rows.Count > 0)
                {
                    
                        TxtPrice2.Text = Dt.Rows[0]["Price"].ToString();
                        TxtPacking2.Text = Dt.Rows[0]["Packing"].ToString();
                        TxtSales2.Text = Dt.Rows[0]["SalesTax"].ToString();
                        TxtFor2.Text = Dt.Rows[0]["Forwarding"].ToString();
                        TxtEd2.Text = Dt.Rows[0]["ED"].ToString();
                        TxtDelivery2.Text = Dt.Rows[0]["Delivery"].ToString();
                        TxtInsurance2.Text = Dt.Rows[0]["Insurance"].ToString();
                        TxtPayment2.Text = Dt.Rows[0]["Payment"].ToString();
                    
                }

                Dt = BL.SupplierQuotionSelect1(TxtPurIndNo.Text, Convert.ToString(GrdflxSuppQuotComp[SelectedRow, 1]).ToString(), Convert.ToString(GrdflxSuppQuotComp[SelectedRow, 13]).ToString(), "FillInner", "", "", "");
                if (Dt.Rows.Count > 0)
                {
                    
                        TxtPrice3.Text = Dt.Rows[0]["Price"].ToString();
                        TxtPacking3.Text = Dt.Rows[0]["Packing"].ToString();
                        TxtSales3.Text = Dt.Rows[0]["SalesTax"].ToString();
                        TxtFor3.Text = Dt.Rows[0]["Forwarding"].ToString();
                        TxtEd3.Text = Dt.Rows[0]["ED"].ToString();
                        TxtDelivery3.Text = Dt.Rows[0]["Delivery"].ToString();
                        TxtInsurance3.Text = Dt.Rows[0]["Insurance"].ToString();
                        TxtPayment3.Text = Dt.Rows[0]["Payment"].ToString();
                    
                }
            
        }

        private void FrmGenMatReq_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar == 13)
            {
                SW.SWFormKeyPress(this, e.KeyChar);
            }
            SW.EscapeEvent(this, e);
        }

        private void TxtReqNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            TxtEntryDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
        }

        private void TxtAccYear_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtAccYear_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void FrmGenMatReq_FormClosing(object sender, FormClosingEventArgs e)
        {
            if (e.CloseReason == CloseReason.TaskManagerClosing)
            {
                SqlConnection con = SW.SwotConnection();
                con.Open();
                SqlCommand cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0 Where UserName='" + MdlAuto.StrUserName + "'", con);
                SqlDataReader TheReader = cmd.ExecuteReader();
                TheReader.Close();
                cmd.Dispose();
                con.Close();
                Environment.Exit(0);
            }
            e.Cancel = true;
            SW.SetFunctionalrights("Purchase", "Quotation Comparison");
            SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");
        }

        private void FillGrid()
        {
            GrdSSupQuoComp.Rows.Count = 1;
            con = SW.SwotConnection();
            DataTable Dt = new DataTable();
            Dt = BL.SupplierQuotionSelect1("", "", "", "Fill", "", CurrentPageIndex.ToString(), CmbPageSize.Text);
            int row = Dt.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdSSupQuoComp.Rows.Add();
                    GrdSSupQuoComp[i+1, 1] = Dt.Rows[i]["EntryNo"].ToString();
                    GrdSSupQuoComp[i+1, 2] = Convert.ToDateTime(Dt.Rows[i]["Entrydate"]).ToString("dd/MM/yyyy");

                }
                SW.SWRowHeaderNocomp(GrdSSupQuoComp);
            }
        }

        private void FillGrid1()
        {
            GrdSSupQuoComp.Rows.Count = 1;
            con = SW.SwotConnection();
            DataTable Dt = new DataTable();
            Dt = BL.SupplierQuotionSelect1("", "", "", "Fill1", "", "", "");
            int row = Dt.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdSSupQuoComp.Rows.Add();
                    GrdSSupQuoComp[i + 1, 1] = Dt.Rows[i]["EntryNo"].ToString();
                    GrdSSupQuoComp[i + 1, 2] = Convert.ToDateTime(Dt.Rows[i]["Entrydate"]).ToString("dd/MM/yyyy");
                }
                SW.SWRowHeaderNocomp(GrdSSupQuoComp);
            }
        }

        private void TxtSReq_TextChanged(object sender, EventArgs e)
        {
           // GrdSSupQuoComp.Rows.Count = 1;
           // con = SW.SwotConnection();
           // DataTable Dt = new DataTable();
           // Dt = BL.SupplierQuotionSelect1(TxtSEntNo.Text, "", "", "SelectHd", "","","");
           // int row = Dt.Rows.Count;
           //if (row > 0)
           //{
           //    for (int i = 0; i < row; i++)
           //    {
           //        GrdSSupQuoComp.Rows.Add();
           //        GrdSSupQuoComp[i+1, 1] = Dt.Rows[i]["EntryNo"].ToString();
           //        GrdSSupQuoComp[i+1, 2] = Convert.ToDateTime(Dt.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
           //        i += 1;
           //    }
           //    SW.SWRowHeaderNocomp(GrdSSupQuoComp);
           //}
        }

        private void FrmGenMatReq_Activated(object sender, EventArgs e)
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                SW.SetFunctionalrights("Purchase", "Quotation Comparison");
                
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                GrdflxSuppQuotComp.Rows.Count = 1;
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                BtnSubmit.Text = "&Submit";
                GrdflxSuppQuotComp.Focus();
                FillGrid();
                TxtLocationCode.Enabled = true;
                TxtLocationCode.BackColor = Color.White;
                TxtLocationCode.Focus();
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                CodeGen();
                StrAction = "Save";
               
            }
            else
            {
                StrAction = "Update";
            }
            if (TxtLocationCode.Text == "")
            {
                MessageBox.Show("Location Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Stop);
                TxtLocationCode.Focus();
            }
            else
            {
                if (SW.ValidateForm(this))
                {
                    if (SW.SWFlxGridValidate(GrdflxSuppQuotComp))
                    {
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                        }
                    }
                }
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            TxtSEntNo.Clear();
            FillGrid1();
            TxtSEntNo.Focus();
        }

        private void TbCtrlGenMatReq_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (TbCtrlGenMatReq.SelectedTab.Text == "Edit")
            {
                //StrAction = "Save";
                //StrAction = "Cancel";
                //SW.SWFormButtonStatus(this, "Cancel");
                if (Convert.ToDouble(GrdSSupQuoComp.Rows.Count) > 1)
                {
                    CmbPageSize.SelectedIndex = 0;
                    this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                }
                FillGrid();
            }
            else
            {
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                if (StrAction == "Cancel")
                {
                    //StrAction = "Save";
                    //BtnSubmit.Text = "&Submit";
                }
            }
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupQuptComp");
                FrmV.ShowDialog(this);
            }
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            LblHp.Visible = true;
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupQuptComp");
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
            if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupQuptComp");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            LblHp.Visible = false;
        }

        private void TxtDepName_DoubleClick(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("Department");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupQuptComp");
                FrmV.ShowDialog(this);
            }
        }

        private void TxtDepName_Enter(object sender, EventArgs e)
        {
            LblHp1.Visible = true;
        }

        private void TxtDepName_KeyDown(object sender, KeyEventArgs e)
        {
            if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Department");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupQuptComp");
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

        private void TxtDepName_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Department");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupQuptComp");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void TxtDepName_Leave(object sender, EventArgs e)
        {
            LblHp1.Visible = false;
        }

        private void TxtPreBy_DoubleClick(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("Prepared");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupQuptComp");
                FrmV.ShowDialog(this);
            }
        }

        private void TxtPreBy_Enter(object sender, EventArgs e)
        {
            LblHp1.Visible = true;
        }

        private void TxtPreBy_Leave(object sender, EventArgs e)
        {
            LblHp1.Visible = false;
        }

        private void TxtPreBy_KeyDown(object sender, KeyEventArgs e)
        {
            if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Prepared");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupQuptComp");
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

        private void TxtPreBy_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Prepared");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupQuptComp");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void TxtVeriBy_DoubleClick(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("Verified");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupQuptComp");
                FrmV.ShowDialog(this);
            }
        }

        private void TxtVeriBy_Enter(object sender, EventArgs e)
        {
            LblHp2.Visible = true;
        }

        private void TxtVeriBy_Leave(object sender, EventArgs e)
        {
            LblHp2.Visible = false;
        }

        private void TxtVeriBy_KeyDown(object sender, KeyEventArgs e)
        {
            if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Verified");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupQuptComp");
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

        private void TxtVeriBy_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Verified");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupQuptComp");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void TxtAppBy_DoubleClick_1(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("Approved");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupQuptComp");
                FrmV.ShowDialog(this);
            }
        }

        private void TxtAppBy_Enter_1(object sender, EventArgs e)
        {
            LblHp3.Visible = true;
        }

        private void TxtAppBy_Leave_1(object sender, EventArgs e)
        {
            LblHp3.Visible = false;
        }

        private void TxtAppBy_KeyDown_1(object sender, KeyEventArgs e)
        {
            if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Approved");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupQuptComp");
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

        private void TxtAppBy_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Approved");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupQuptComp");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void BtnSchCancel_Click(object sender, EventArgs e)
        {
            PnlSchedule.Visible = false;
            GrpBOX7.Visible = true;
        }

        private void TxtSEntNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("SupQuotComp");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupQuptComp");
            FrmV.ShowDialog(this);
        }

        private void TxtSEntNo_Enter(object sender, EventArgs e)
        {
            label7.Visible = true;
        }

        private void TxtSEntNo_Leave(object sender, EventArgs e)
        {
            label7.Visible = false;
        }

        private void TxtSEntNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("SupQuotComp");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupQuptComp");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }

            e.Handled = true;
        }

        private void TxtSEntNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("SupQuotComp");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupQuotComp");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void TxtEntryDate_Leave(object sender, EventArgs e)
        {
            if (TxtEntryDate.Text.Length < 10)
            {
                SW.IsDate(TxtEntryDate.Text);
                TxtEntryDate.Clear();
            }
        }

        private void TxtPurIndNo_DoubleClick(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("PurInd");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupQuptComp");
                FrmV.ShowDialog(this);
            }
        }

        private void TxtPurIndNo_Enter(object sender, EventArgs e)
        {
            LblHp4.Visible = true;
        }

        private void TxtPurIndNo_Leave(object sender, EventArgs e)
        {
            LblHp4.Visible = false;
        }

        private void TxtPurIndNo_KeyDown(object sender, KeyEventArgs e)
        {
            if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("PurInd");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupQuptComp");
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

        private void TxtPurIndNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("PurInd");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupQuptComp");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void TxtPurIndNo_TextChanged(object sender, EventArgs e)
        {
            Fill();
            int i = 0;
            if (Convert.ToString(GrdflxSuppQuotComp[i, 1]) != "")
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (SW.ChkRepeatData("Tbl_SupplierQuotCompDt", "ItemCode", Convert.ToString(GrdflxSuppQuotComp[i, 1])) == false)
                    {
                        GrdflxSuppQuotComp.Rows.Count = 1;
                        TxtPurIndNo.Clear();
                    }
                    SW.SWRowHeaderNocomp(GrdflxSuppQuotComp);
                }
            }
        }

        private void GrdflxSuppQuotComp_Click(object sender, EventArgs e)
        {
            if (GrdflxSuppQuotComp.ColSel == 17)
            {
                PnlSchedule.Visible = true;
                PnlSchedule.BringToFront();
                hide();
                FillInner();
                GrpBOX7.Visible = false;
            }
        }

        private void GrdSSupQuoComp_Click(object sender, EventArgs e)
        {
            if (GrdSSupQuoComp.MouseRow > 0)
            {
                int selectedRow = GrdSSupQuoComp.Row;
                if (selectedRow != -2)
                {
                    if (Convert.ToString(GrdSSupQuoComp[selectedRow, 1]) != "")
                    {
                        if (GrdSSupQuoComp.ColSel == 3)
                        {
                            SW.SetFunctionalrights("Purchase", "Quotation Comparison");
                          
                            StrAction = "Update";
                            BtnSubmit.Text = "&Update";
                            string sp = (Convert.ToString(GrdSSupQuoComp[selectedRow, 1]));
                            TxtEntryNo.Text = Convert.ToString(GrdSSupQuoComp[selectedRow, 1]);
                            string[] no = sp.Split('/');
                            TxtEntryNo.Text = no[0].Substring(no[0].Length - 5, 5);
                            TxtEntryDate.Text = Convert.ToString(GrdSSupQuoComp[selectedRow, 2]);
                            DisplayHeaderTable("SelectHd", Convert.ToString(GrdSSupQuoComp[selectedRow, 1]));
                            DisplayDtTable("SelectDt", Convert.ToString(GrdSSupQuoComp[selectedRow, 1]));
                            TbCtrlGenMatReq.SelectedTab = Add;
                            GrdflxSuppQuotComp.Focus();
                            SW.SWFormButtonStatus(this, "Update");
                            TxtLocationCode.Enabled = false;
                            TxtLocationCode.BackColor = Color.LightGray;
                            GrdSSupQuoComp.Col = 1;
                        }
                        else if (GrdSSupQuoComp.ColSel == 4)
                        {
                            SW.SetFunctionalrights("Purchase", "Quotation Comparison");
                            if (MdlAuto.StrDelete == "0")
                            {
                                MessageBox.Show("Delete not allowed", CompanyName);
                                return;
                            }
                            GrdSSupQuoComp.Col = 1;
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.SupplierQuotionSelect1(Convert.ToString(GrdSSupQuoComp[selectedRow, 1]), "", "", "Delete", MdlAuto.StrUserName, "", "");
                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                if (StrDeleteErrorResult == "No Error")
                                {
                                    MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                                }
                                else
                                {
                                    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                }
                                SW.SWCntrlsClear(this);
                                CmbPageSize.SelectedIndex = 0;
                                this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                                Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                                TxtSEntNo.Clear();
                                FillGrid();
                                GrdSSupQuoComp.Col = 1;
                            }
                        }
                    }
                }
            }
        }

     

        private void FillData(DataTable dt)
        {
            GrdSSupQuoComp.Rows.Count = 1;
            int row = dt.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdSSupQuoComp.Rows.Add();
                    GrdSSupQuoComp[i + 1, 1] = dt.Rows[i]["EntryNo"].ToString();
                    GrdSSupQuoComp[i + 1, 2] = Convert.ToDateTime(SW.SWGet_Name("EntryDate", "Tbl_SupplierQuotCompHd", "EntryNo", dt.Rows[i]["EntryNo"].ToString())).ToString("dd/MM/yyyy");
                }
                SW.SWRowHeaderNocomp(GrdSSupQuoComp);
            }
        }

        private void TxtPageNo_Validated(object sender, EventArgs e)
        {
            if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
            {
                SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
            }
        }

        private void TxtPageNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtPageNo.Text, e);
        }

        private void TxtPageNo_TextChanged(object sender, EventArgs e)
        {
            if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
                }

                if (Convert.ToInt32(TxtPageNo.Text) > TotalPage)
                {
                    MessageBox.Show(" Maximum pages are " + TotalPage + "");
                }
            }
            else
            {
                TxtPageNo.Clear();
                TxtPageNo.Focus();
            }
        }

        private void CalculateTotalPages(int PageSize)
        {
            dt = BL.SupplierQuotionSelect1("", "", "", "Fill1", "","","");
            int rowCount = dt.Rows.Count;
            this.TotalPage = rowCount / PageSize;
            if (rowCount % PageSize > 0) // if remainder is more than  zero 
            {
                this.TotalPage += 1;
            }
        }

        private void FrmSuppQuotCompar_Activated(object sender, EventArgs e)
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

        private void BtnPrevious_Click_1(object sender, EventArgs e)
        {
            this.CurrentPageIndex = 1;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid();
        }

        private void BtnFirst_Click_1(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex > 1)
            {
                this.CurrentPageIndex--;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid();
            }
        }

        private void BtnNext_Click_1(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex < this.TotalPage)
            {
                this.CurrentPageIndex++;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid();

            }
        }

        private void BtnLast_Click_1(object sender, EventArgs e)
        {
            this.CurrentPageIndex = TotalPage;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid();
        }

        private void TxtPageNo_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtPageNo.Text, e);
        }

        private void TxtPageNo_TextChanged_1(object sender, EventArgs e)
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

        private void TxtPageNo_Validated_1(object sender, EventArgs e)
        {
            if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
            {
                SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
            }
        }

        private void button5_Click(object sender, EventArgs e)
        {
            if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
            {
                if (Convert.ToInt32(TxtPageNo.Text) - 1 < this.TotalPage)
                {
                    CurrentPageIndex = Convert.ToInt32(TxtPageNo.Text);
                    FillGrid();
                }
            }
            else
            {
                MessageBox.Show("Page Number Should Not be Empty");
            }
        }

        private void CmbPageSize_SelectedIndexChanged(object sender, EventArgs e)
        {
            CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
            this.CurrentPageIndex = 1;
            Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
            if (this.TotalPage > 0)
            {
                TxtPageNo.Text = "1";
            }
            FillGrid();
            TxtPageNo_Validated_1("", e);
            TxtSEntNo.Focus();
        }
        private void hide()
        {
            TxtPrice1.Clear();
            TxtSalesTax1.Clear();
            TxtEd1.Clear();
            TxtInsurance1.Clear();
            TxtPack1.Clear();
            TxtForward1.Clear();
            TxtDelivery1.Clear();
            TxtPayment1.Clear();

            TxtPrice2.Clear();
            TxtSales2.Clear();
            TxtEd2.Clear();
            TxtInsurance2.Clear();
            TxtPacking2.Clear();
            TxtFor2.Clear();
            TxtDelivery2.Clear();
            TxtPayment2.Clear();

            TxtPrice3.Clear();
            TxtSales3.Clear();
            TxtEd3.Clear();
            TxtInsurance3.Clear();
            TxtPacking3.Clear();
            TxtFor3.Clear();
            TxtDelivery3.Clear();
            TxtPayment3.Clear();
            
        }


        private void BtnProcess_Click(object sender, EventArgs e)
        {
            if (TxtSEntNo.Text != "")
            {
                GrdSSupQuoComp.Rows.Count = 1;
                con = SW.SwotConnection();
                DataTable Dt = new DataTable();
                Dt = BL.SupplierQuotionSelect1(TxtSEntNo.Text, "", "", "SelectHd", "", "", "");
                int row = Dt.Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        GrdSSupQuoComp.Rows.Add();
                        GrdSSupQuoComp[i + 1, 1] = Dt.Rows[i]["EntryNo"].ToString();
                        GrdSSupQuoComp[i + 1, 2] = Convert.ToDateTime(Dt.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                        i += 1;
                    }
                    SW.SWRowHeaderNocomp(GrdSSupQuoComp);
                }
            }
            else
            {
                MessageBox.Show("Select Entry No",SW.strCompanyName);
            }
        }

        private void TxtLocationCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void GrpBOX7_Enter(object sender, EventArgs e)
        {

        }
    }
}
        
    
