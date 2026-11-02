using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.OleDb;
using System.Data.SqlClient;
using C1.Win.C1FlexGrid;
using System.Configuration;
using System.Timers;
using System.Reflection;
using System.Resources;
using System.IO;
using System.Net;

namespace SWOT_MFG
{
    public partial class FrmItemDetails : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult, GroupCode = "", TmpInc,UpdateCustPart="";
        String Item, ItemNameFlag = "1";
        DataTable dt = new DataTable();
        String UplodeFile = "";
        string FileExtension = "";
        SaveFileDialog sfd = new SaveFileDialog();
        int Alpha1, Alpha2;
        int Alphachk1, Alphachk2;
        int RevisionNo;
        DataTable DtData5 = new DataTable();
        DataTable DtAllocate5 = new DataTable();
        DataRow DRow5;
        String OperationCode;
        string MainCode1 = "";
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;
        String ApproveItemNew = ""; 


        public FrmItemDetails(string Item = "")
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            bindStdDrop();

            if (!String.IsNullOrEmpty(Item))
            {
                TxtItemcode.Text = Convert.ToString(Item);
                ApproveItemNew = Convert.ToString(Item);
                //lblAppStatus.Visible = true;
                //CmbStatus.Visible = true;
                CmbStatus.Text = "Pending";
                ChkApproval.Visible = true;

                DisplayHeaderTable(Item, "SelectHd");
                displayEqulaItem(Item, "EqualItem");
                displayWorkCenter(Item, "WorkCenter");
                DisplayHeaderTable1(Item, "DrawRevNo");
                DisplayDtTable1(Item, "Update");
                BtnSubmit.Text = "&Update";
                StrAction = "Update";


            }
             
               
        }
        public void call()
        {
            StrAction = "Update";
            BtnSubmit.Text = "&Update";
        }

        private void bindStdDrop()
        {
            DataTable dt1 = null;
            dt1 = BL.StandardMaster("", "", SWOT_MFG.MdlAuto.StrUserName, "", "Select","");

            DataRow dr = dt1.NewRow();
            dr["StandardName"] = "Select";
            dr["StandardCode"] = 0;
            dt1.Rows.InsertAt(dr, 0);

            CmbStd.DataSource = dt1;
            CmbStd.ValueMember = "StandardCode";
            CmbStd.DisplayMember = "StandardName";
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
      
        private void FrmVendor_Load(object sender, EventArgs e)
        {

            //TxtItemcode.Text = Convert.ToString(Item);
            if (!String.IsNullOrEmpty(TxtItemcode.Text))
            {
            }
            else
            {
                SW.SWFormColor(this);
                SW.SWRowHeaderNocomp(GrdflxEqualItem);
                SW.SWRowHeaderNocomp(GrdItemDetails);
                SW.SetFunctionalrights("Purchase", "Item Master");
                StrAction = "Save";
                SW.SWFormColor(this);
                SW.SWFormButtonStatus(this, "Save");
                if (MdlAuto.StrAdd == "0")
                {
                    BtnSubmit.Enabled = false;
                }
                else
                {
                    BtnSubmit.Enabled = true;
                }
                bindStdDrop();
                bindGradeDrop(CmbStd.SelectedValue.ToString());
                chkRev.Visible = false;
                lblAppStatus.Visible = false;
                CmbStatus.Visible = false;
                LblReason.Visible = false;
                TxtReason.Visible = false;
                TxtReason.Clear();
                //TxtBrandName.Text = "Vidiem";
                TxtMaingroup.Focus();
                AutoComplete();
                FillLocation();
                Digit();
                GrpRev.Visible = false;
                // CmbMatType.Text ="Select";
                // CboMatType.Text = "Select";
                CboMatType.Visible = true;

                // CboMatType.SelectedIndex = 0;
                //CmbMatType.SelectedIndex = 0;
                TxtType.SelectedIndex = 0;
                cmbserial.SelectedIndex = 2;
                cmbItemCategory.SelectedIndex = -1;
                CmbClassification.SelectedIndex = 0;
                cmbItemCategory.SelectedIndex = 0;
                CmbItemType.SelectedIndex = 0; CmbImport.SelectedIndex = 0;
                //CmbMould.SelectedIndex = 0;
                CobExDuty.SelectedIndex = 0; CobTax.SelectedIndex = 0; cmbserial.SelectedIndex = 2;
                CmbBom.SelectedIndex = 0;
                //CmbStd.SelectedIndex = 0;
                //GrdflxEqualItem.Rows.Count = 0;
                GrdflxEqualItem.Rows.Count = 2;
                LBL29.Visible = false;
                LblMaxIss.Visible = false;
                LblMinIss.Visible = false;
                TxtMinIssue.Visible = false;
                TxtMinUom.Visible = false;
                TxtMaxIssue.Visible = false;
                TxtMaxUom.Visible = false;
                CmbPageSize.SelectedIndex = 0;
                this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                TxtPageNo.Text = "1";
                //TxtDensity.Text = "7.85";
                cmpinspReq.SelectedIndex = 0;
                CmbValuation.SelectedIndex = 0;
                chkRev.Checked = false;
                TxtCartBox.Clear();
                TxtLayer.Clear();
                TxtPeCover.Clear();
                TxtReq.Clear();
                TxtMake.Clear();
                ChkRevNo.Visible = false;

                DtData5.Columns.Add(new DataColumn("ItemCode", typeof(String)));
                DtData5.Columns.Add(new DataColumn("ItemName", typeof(String)));
                DtData5.Columns.Add(new DataColumn("DocNo", typeof(String)));
                DtData5.Columns.Add(new DataColumn("DocName", typeof(String)));
                DtData5.Columns.Add(new DataColumn("DocUpload", typeof(String)));
                DtData5.Columns.Add(new DataColumn("SINO", typeof(int)));
                string Date1 = SW.SWDateNow().ToString("hh:mm:ss");
                TxtDrwRevDt.Text = Convert.ToDateTime(DTP3.Text).ToString("dd/MM/yyyy") + " " + Date1;

                Category();
            }
            
        }

        private void AutoItemCode()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (TxtSubGrpCode.Text != "")
                {
                    Alpha1 = 0;
                    Alpha2 = 0;
                    string alpha = "ABCDEFGHIJKLMNOPQRSTUVWXYZ";
                    String Albhapet2 = Convert.ToString(alpha[Alpha2]);
                    String Albhapet1 = Convert.ToString(alpha[Alpha1]);

                    string TmpStr;
                    dt = BL.SelectItemDetails("","Code", TxtMainGrpCode.Text, TxtSubGrpCode.Text, "", "", "");
                    if (dt.Rows.Count >= 0)
                    {
                        TmpStr = dt.Rows[0]["IncNo"].ToString();
                        if (TmpStr == "0" || TmpStr == "" || TmpStr == null)
                        {
                            TmpInc = "0001";
                            //OperationCode = GroupCode + TxtMaingroup.Text + "-" + TxtSubGroup.Text + TmpInc;
                            OperationCode = GroupCode + TxtMainGrpCode.Text + "-" + TxtSubGrpCode.Text + TmpInc;

                            TxtItemcode.Text = OperationCode.ToString() + "-" + Albhapet1.ToString() + Albhapet2.ToString();
                        }
                        else
                        {
                            TmpInc = Convert.ToString(string.Format("{0:D4}", Convert.ToInt64(TmpStr) + 1));
                            //OperationCode = GroupCode + TxtMaingroup.Text + "-" + TxtSubGroup.Text + TmpInc;
                            OperationCode = GroupCode + TxtMainGrpCode.Text + "-" + TxtSubGrpCode.Text + TmpInc;

                            TxtItemcode.Text = OperationCode.ToString() + "-" + Albhapet1.ToString() + Albhapet2.ToString();
                        }
                    }
                    //SW.SwotConnection().Close();
                }
            }
        }

        private void FrmVendor_KeyPress(object sender, KeyPressEventArgs e)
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

        public void Callsearch(string _strOpt)
        {
            SW.ApplicationLog("1/Item Details/Callsearch/15");
            switch (_strOpt)
            {
                case "Product":
                    SW.SWComSearch("PurchaseCallSearch", "ITEMMASTERPRODUCT", "Product", TxtSCategory.Text, TxtfMaingroupCode.Text, TxtfSubgroupCode.Text, TxtFilterCustomerNo.Text, "", "", "", "", "");

                    break;
                case "Category":
                    SW.SWComSearch("PurchaseCallSearch", "MAINGROUPMASTER", "Category", "", "", "", "", "", "", "", "", "");
                    break;

                case "AccountLedger":
                    SW.SWComSearch("PurchaseCallSearch", "AccountLedger", "AccountLedger", "", "", "", "", "", "", "", "", "");
                    break;

                case "Group":
                    SW.SWComSearch("PurchaseCallSearch", "ITEMMASTERGROUP", "Group", TxtMainGrpCode.Text, "", "", "", "", "", "", "", "");

                    break;

                case "UOM":
                    SW.SWComSearch("PurchaseCallSearch", "ITEMMASTERUOM", "UOM", "", "", "", "", "", "", "", "", "");
                    break;


                case "CUOM":
                    SW.SWComSearch("PurchaseCallSearch", "ITEMMASTERCUOM", "CUOM", "", "", "", "", "", "", "", "", "");
                    break;

                case "UOMMin":
                    SW.SWComSearch("PurchaseCallSearch", "ITEMMASTERUOMMIN", "UOMMin", "", "", "", "", "", "", "", "", "");
                    break;

                case "UOMMax":
                    SW.SWComSearch("PurchaseCallSearch", "ITEMMASTERUOMMAX", "UOMMax", "", "", "", "", "", "", "", "", "");
                    break;


                case "Class":
                    SW.SWComSearch("PurchaseCallSearch", "ITEMMASTERCLASS", "Class", "", "", "", "", "", "", "", "", "");
                    break;

                case "EqualItem":
                    SW.SWComSearch("PurchaseCallSearch", "ITEMMASTEREQUALITEM", "EqualItem", "", "", "", "", "", "", "", "", "");
                    break;

                case "Tariff":
                    SW.SWComSearch("PurchaseCallSearch", "ITEMMASTERTARIFF", "Tariff", "", "", "", "", "", "", "", "", "");

                    break;
                case "FilterMainGroup":
                    SW.SWComSearch("PurchaseCallSearch", "ITEMMASTERFILTERMAIN", "FilterMainGroup", TxtSCategory.Text, TxtfSubgroupCode.Text, TxtFilterCustomerNo.Text, "", "", "", "", "", "");

                    break;
                case "FilterSubGroup":
                    SW.SWComSearch("PurchaseCallSearch", "ITEMMASTERFILTERSUB", "FilterSubGroup", TxtSCategory.Text, TxtfMaingroupCode.Text, TxtFilterCustomerNo.Text, "", "", "", "", "", "");

                    break;
                case "FilterCusPart":
                    SW.SWComSearch("PurchaseCallSearch", "ITEMMASTERFILTERCUSPART", "FilterCusPart", TxtSCategory.Text, TxtfMaingroupCode.Text, TxtfSubgroupCode.Text, "", "", "", "", "", "");

                    break;

                case "UOM1":
                    SW.SWComSearch("PurchaseCallSearch", "ITEMMASTERUOM", "UOM1", "", "", "", "", "", "", "", "", "");
                    break;
                case "WareHouse":
                    SW.SWComSearch("PurchaseCallSearch", "ITEMMASTERWARE", "WareHouse", "", "", "", "", "", "", "", "", "");
                    break;
                case "WorkCenter":
                    SW.SWComSearch("PurchaseCallSearch", "ITEMMASTERWARE", "WorkCenter", "", "", "", "", "", "", "", "", "");
                    break;
                case "CostCenter":
                    SW.SWComSearch("PurchaseCallSearch", "ITEMMASTERCOST", "CostCenter", "", "", "", "", "", "", "", "", "");
                    break;
                case "Color":
                    SW.SWComSearch("PurchaseCallSearch", "Color", "Color", "", "", "", "", "", "", "", "", "");
                    break;
            }
            SW.ApplicationLog("1/Item Details/Callsearch/16");
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            SW.ApplicationLog("1/Item Details/Callsearch/15");
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Tariff":
                    TxtTarNo.Text = FrmViewNew.listvar;
                    break;

                case "FilterCusPart":
                    TxtFilterCustomerNo.Text = FrmViewNew.listvar;
                    break;

                case "FilterMainGroup":
                    TxtfMaingroupCode.Text = FrmViewNew.listvar;
                    TxtfMaingroupName.Text = FrmViewNew.ListSubVar;
                    break;

                case "Color":
                    TxtColor.Text = FrmViewNew.listvar;
                    TxtColorName.Text = FrmViewNew.ListSubVar;
                    break;

                case "AccountLedger":
                    txtAccountLedger.Text = FrmViewNew.listvar;
                    txtaccountName.Text = FrmViewNew.ListSubVar;
                    break;

                case "FilterSubGroup":
                    TxtfSubgroupCode.Text = FrmViewNew.listvar;
                    TxtfSubgroupName.Text = FrmViewNew.ListSubVar;
                    break;

                case "Product":
                    TxtSCategory.Text = FrmViewNew.listvar;
                    TxtSItemName.Text = FrmViewNew.ListSubVar;
                    break;

                case "EqualItem":
                    int CurRow = GrdflxEqualItem.RowSel;
                    //if ((GrdflxEqualItem.RowSel + 1) == CurRow)
                    {
                        if (SW.SWFlexGridCheckReaptedTwo(GrdflxEqualItem, FrmViewNew.listvar, FrmViewNew.ListSubVar, 1, 2))
                        {
                            //GrdflxEqualItem.Rows.Add();
                            GrdflxEqualItem[CurRow, 1] = FrmViewNew.listvar;
                            GrdflxEqualItem[CurRow, 2] = FrmViewNew.ListSubVar;
                            GrdflxEqualItem[CurRow, 3] = FrmViewNew.ListSubVar1;


                        }
                        else
                        {
                            MessageBox.Show("This Item Code are Already Exist", SW.strCompanyName);
                        }
                        SW.SWRowHeaderNocomp(GrdflxEqualItem);
                    }
                    break;

                case "WorkCenter":
                    int CurRow1 = FlexWorkCenter.RowSel;
                    //if ((GrdflxEqualItem.RowSel + 1) == CurRow)
                    {
                        if (SW.SWFlexGridCheckReaptedTwo(FlexWorkCenter, FrmViewNew.listvar, FrmViewNew.ListSubVar, 1, 2))
                        {
                            //GrdflxEqualItem.Rows.Add();
                            FlexWorkCenter[CurRow1, 1] = FrmViewNew.listvar;
                            FlexWorkCenter[CurRow1, 2] = FrmViewNew.ListSubVar;                            
                        }
                        else
                        {
                            MessageBox.Show("This Work Center Code are Already Exist", SW.strCompanyName);
                        }
                        SW.SWRowHeaderNocomp(FlexWorkCenter);
                    }
                    break;

                case "Category":
                    TxtMainGrpCode.Text = FrmViewNew.listvar;
                    TxtMaingroup.Text = FrmViewNew.ListSubVar;
                    CmbCategory.Text = FrmViewNew.ListSubVar;
                    TxtSubGroup.Focus();
                    break;

                case "Group":
                    TxtSubGrpCode.Text = FrmViewNew.listvar;
                    TxtSubGroup.Text = FrmViewNew.ListSubVar;
                    TxtItemName.Focus();
                    break;

                case "UOM":
                    TxtUom.Text = FrmViewNew.listvar;
                    txtpurchaseUom.Text = FrmViewNew.listvar;
                    TxtCost.Focus();
                    break;

                case "CUOM":
                    txtConversionUom.Text = FrmViewNew.listvar;
                    break;

                case "UOMMin":
                    TxtMinUom.Text = FrmViewNew.listvar;
                    TxtCost.Focus();
                    break;


                case "UOMMax":
                    TxtMaxUom.Text = FrmViewNew.listvar;
                    TxtCost.Focus();
                    break;

                case "Class":
                    TxtClass.Text = FrmViewNew.ListSubVar;
                    CmbClassification.Focus();
                    break;
                case "UOM1":
                    txtpurchaseUom.Text = FrmViewNew.listvar;
                    break;
                case "CostCenter":
                    TxtCostCenter.Text = FrmViewNew.ListSubVar;
                    break;
                case "WareHouse":
                    TxtWareHouseCode.Text = FrmViewNew.listvar;
                    TxtWarehouseName.Text = FrmViewNew.ListSubVar;
                    break;
            }
            SW.ApplicationLog("1/Item Details/Callsearch/16");
        }

        private void CalcFormula()
        {
            switch (CboMatType.Text)
            {
                case "Solid Round":
                    TxtWght.Text = Convert.ToString(((3.14 * ((Math.Pow(Convert.ToDouble(TxtSp4.Text), 2)) / 4) * Convert.ToDouble(TxtSp1.Text)) / 1000000) * Convert.ToDouble(TxtDensity.Text));
                    break;
                case "Sheet/Plate/Flat":
                    if (TxtDensity.Text == "")
                    {
                        TxtDensity.Text = "7.85";
                    }
                    TxtWght.Text = Convert.ToString(((Convert.ToDouble(TxtSp1.Text) * Convert.ToDouble(TxtSp4.Text) * Convert.ToDouble(TxtSp7.Text)) / 1000000 * Convert.ToDouble(TxtDensity.Text)));
                    break;
                case "Round Tube":
                    TxtWghtMtr.Text = Convert.ToString((Convert.ToDouble(TxtSp4.Text) - Convert.ToDouble(TxtSp7.Text)) * (Convert.ToDouble(TxtSp7.Text) * 0.024653));
                    TxtWght.Text = Convert.ToString((Convert.ToDouble(TxtWghtMtr.Text) * Convert.ToDouble(TxtSp1.Text)) / 1000);
                    break;
                case "Rectangular Tube":
                    int L = 0;
                    int B = 0;
                    if (TxtSp4.Text.IndexOf('X') > 0)
                    {
                        L = Convert.ToInt32(TxtSp4.Text.Substring(1, TxtSp4.Text.IndexOf('X') - 1));
                        B = Convert.ToInt32(TxtSp4.Text.Substring(TxtSp4.Text.IndexOf('X') + 1, TxtSp4.Text.Length));
                    }
                    TxtWghtMtr.Text = Convert.ToString(((2 * (L + B) / 3.14) - Convert.ToDouble(TxtSp7.Text)) * Convert.ToDouble(TxtSp7.Text) * 0.024653);
                    TxtWght.Text = Convert.ToString((Convert.ToDouble(TxtWghtMtr.Text) * Convert.ToDouble(TxtSp1.Text)) / 1000);
                    break;
                case "Angles":
                    TxtWghtMtr.Text = Convert.ToString(((Convert.ToDouble(TxtSp1.Text) * Convert.ToDouble(TxtSp1.Text) * Convert.ToDouble(TxtSp7.Text)) * Convert.ToDouble(TxtDensity.Text) / 1000000));
                    TxtWght.Text = Convert.ToString((Convert.ToDouble(TxtSp1.Text) * Convert.ToDouble(TxtSp1.Text) * Convert.ToDouble(TxtSp7.Text)) * Convert.ToDouble(TxtDensity.Text) / 1000000);
                    break;
                default:
                    if (TxtWghtMtr.Text == "")
                    {
                        TxtWghtMtr.Text = "0.00";
                    }
                    TxtWght.Text = Convert.ToString((Convert.ToDouble(TxtSp1.Text) * Convert.ToDouble(TxtWghtMtr.Text)) / 1000);
                    break;
            }
            if (TxtWghtMtr.Text == "")
            {
                TxtWghtMtr.Text = "0.00";
            }
            if (TxtLandCost.Text == "")
            {
                TxtLandCost.Text = "0.00";
            }
        }

        private void Digit()
        {
            if (TxtSp1.Text == "") TxtSp1.Text = "0.00";
            if (TxtSp2.Text == "") TxtSp2.Text = "0.00";
            if (TxtSp3.Text == "") TxtSp3.Text = "0.00";
            if (TxtSp4.Text == "") TxtSp4.Text = "0.00";
            if (TxtSp5.Text == "") TxtSp5.Text = "0.00";
            if (TxtSp6.Text == "") TxtSp6.Text = "0.00";
            if (TxtSp7.Text == "") TxtSp7.Text = "0.00";
            if (TxtSp8.Text == "") TxtSp8.Text = "0.00";
            if (TxtSp9.Text == "") TxtSp9.Text = "0.00";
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
            SW.ApplicationLog("1/Item Details/InsertTable/15");
            string standard, grade="";
            if (BtnSubmit.Text == "&Submit")
            {
                AutoItemCode();
            }

            dt.Rows.Clear();
            DataTable dt4 = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataTable DtData1 = new DataTable();
            DataTable DtAllocate1 = new DataTable();
            DataTable DtData2 = new DataTable();
            DataTable DtData3 = new DataTable();
            DataTable DtAllocate2 = new DataTable();
            DataTable DtAllocate3 = new DataTable();
            string com = TxtItemcode.Text;

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("LocationCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("LocationName", typeof(string)));
            DtData.Columns.Add(new DataColumn("Applicable", typeof(string)));
            DtData.Columns.Add(new DataColumn("SiNo", typeof(int)));
            for (int i = 0; i < GrdLocation1.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["ItemCode"] = Convert.ToString(com);
                DRow["LocationCode"] = Convert.ToString(GrdLocation1[i + 1, 1]);
                DRow["LocationName"] = Convert.ToString(GrdLocation1[i + 1, 2]);

                string ApplicableVal = "0";

                if (Convert.ToBoolean(GrdLocation1[i + 1, 3]) == true)
                {
                    ApplicableVal = "1";
                }
                else
                {
                    ApplicableVal = "0";
                }

                DRow["Applicable"] = ApplicableVal;
                DRow["SiNo"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            DataRow DRow2 = null;
            DtData2.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DtData2.Columns.Add(new DataColumn("EqualItemCode", typeof(string)));
            DtData2.Columns.Add(new DataColumn("SINO", typeof(int)));
            for (int j = 1; j < GrdflxEqualItem.Rows.Count; j++)
            {
                DRow2 = DtData2.NewRow();
                DRow2["ItemCode"] = Convert.ToString(com);
                DRow2["EqualItemCode"] = Convert.ToString(GrdflxEqualItem[j, 1]);
                DRow2["SINO"] = Convert.ToInt32(j);
                DtData2.Rows.Add(DRow2);
                DtAllocate2 = DtData2;
            }
            DataRow DRow3 = null;
            DtData3.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DtData3.Columns.Add(new DataColumn("WorkCenterCode", typeof(string)));
            DtData3.Columns.Add(new DataColumn("WorkCenterName", typeof(string)));
            DtData3.Columns.Add(new DataColumn("MainStore", typeof(string)));

            for (int k = 1; k < FlexWorkCenter.Rows.Count; k++)
            {
                //if (Convert.ToBoolean(FlexWorkCenter[k , 3]) == true)
                //{
                DRow3 = DtData3.NewRow();
                DRow3["ItemCode"] = Convert.ToString(com);
                DRow3["WorkCenterCode"] = Convert.ToString(FlexWorkCenter[k, 1]);

                string MainStore = "0";


                if (Convert.ToBoolean(FlexWorkCenter[k, 3]) == true)
                {
                    DRow3["MainStore"] = 1;
                }
                else
                {
                    DRow3["MainStore"] = 0;
                }
                DtData3.Rows.Add(DRow3);
                DtAllocate3 = DtData3;
                //}
            }

            string items = TxtItemcode.Text;
            //string item1 = items.Remove(items.Length - 3);

            string ChkRevFlag = "0";

            if (chkRev.Checked == true)
            {
                ChkRevFlag = "1";
            }
            else
            {
                ChkRevFlag = "0";
                RevisionNo = 0;
            }

            string chkissue = "";
            if (ChkBulkIssue.Checked == true)
            {
                chkissue = "1";
            }
            else
            {
                chkissue = "0";
                
               
            }
             string Checknpd = "";
             if (CmbSalesType.Text == "NPD")
             {
                 Checknpd = "1";
             }

             else
             {
                 Checknpd = "0";
             }
            int Inactivate;
            if (ChkDeactivate.Checked == true)
            {
                Inactivate = 1;
            }
            else
            {
                Inactivate = 0;
            }
            int Inspection;
            if (cmpinspReq.Text == "YES")
            {
                Inspection = 1;
            }
            else
            {
                Inspection = 0;
            }

            int ChkConv = 0;
            if (chkConvUom.Checked == true)
            {
                ChkConv = 1;
            }
            else
            {
                ChkConv = 0;

            }

            string strShConvto = null;
            double Thick = 0;
            if (CboMatType.Text.Trim() == "Round Tube" | CboMatType.Text.Trim() == "Solid Round")
            {
                Thick = Convert.ToDouble(TxtSp4.Text);
            }
            else
            {
                if (TxtSp7.Text != "")
                {
                    Thick = Convert.ToDouble(TxtSp7.Text);
                }
                else
                {
                    Thick = 0.00;
                }
            }
            if (OptBlank.Checked == true)
            {
                strShConvto = OptBlank.Text;
            }
            else if (OptCutBit.Checked == true)
            {
                strShConvto = OptCutBit.Text;
            }

            else if (optgraninflow.Checked == true)
            {
                strShConvto = optgraninflow.Text;
            }
            else
            {
                strShConvto = "";
            }

            string SChkCust = "";
            //String Class;
            ////if (CmbClassification.Text == "Select")
            //{
            //    Class = "";
            //}
            //else
            //{
            //    Class = CmbClassification.Text;
            //}
            if (TxtDrawingNoPath.Text != "")
            {
                FileCopy1();
            }
            //if (BtnSubmit.Text == "&Update")
            //{
            //    TxtCustRev.Enabled = false;
                
            //}
            //if (chkRev.Checked == true)
            //{
            //    TxtCustRev.Enabled = true;
            //}
            string ChkApproved = "";
            if (ChkApproval.Checked == true)
            {
                ChkApproved = "1";
            }
            else
            {
                ChkApproved = "0";
            }
            string chkToler  = "";
            if (ChkTolerance.Checked == true)
            {
                chkToler = "1";
            }
            else
            {
                chkToler = "0";
            }


            string ChkLaser = "";
            if (ChLaser.Checked == true)
            {
                ChkLaser = "1";
            }
            else
            {
                ChkLaser = "0";
            }



            string ChkDrwRev = "";
            if (ChkRevNo.Checked == true)
            {
                ChkDrwRev = "1";
            }
            else
            {
                ChkDrwRev = "0";
            }
        

            if (BtnSubmit.Text == "&Submit")
            {
                if (CmbStd.SelectedValue.ToString() == "" || CmbStd.SelectedValue.ToString() == null)
                    standard = "0";
                else
                    standard = CmbStd.SelectedValue.ToString();
                if (TxtGrade.SelectedValue.ToString() == "" || TxtGrade.SelectedValue.ToString() == null)
                    grade = "0";
                else
                    grade = TxtGrade.SelectedValue.ToString();
                DtAllocate5 = DtData5;

                dt = BL.ItemDetails(TxtMainGrpCode.Text, TxtSubGrpCode.Text, items, TxtItemName.Text, TxtUom.Text, TxtCost.Text, TxtMinQty.Text, TxtMaxQty.Text,
                TxtComName.Text, TxtTarNo.Text, SW.Combobox(CobExDuty.Text), SW.Combobox(CobTax.Text), SWOT_MFG.MdlAuto.StrUserName, SW.SWDateNow().ToString(),
                FlagType, TmpInc, Alpha1, Alpha2, TxtReason.Text, ChkRevFlag, RevisionNo, txtRevDate.Text, TxtItemcode.Text, SW.Combobox(cmbserial.Text), TxtBrandName.Text,
                TxtProductSeries.Text, TxtModel.Text, TxtReorder.Text, TxtMinOreder.Text, TxtWatts.Text, TxtVoltage.Text, SW.Combobox(CmbBom.Text), DtAllocate,
                TxtClass.Text, SW.Combobox(CmbClassification.Text), SW.Combobox(CmbItemType.Text), SW.Combobox(CmbImport.Text), SW.Combobox(CmbMould.Text), TxtHeight.Text,
                TxtWeight.Text, TxtThick.Text, TxtColour.Text, TxtDrawingNo.Text, TxtMinIssue.Text, TxtMaxIssue.Text, TxtMinUom.Text, TxtMaxUom.Text, chkissue, Inactivate,
                Inspection, ChkConv, txtConversionUom.Text, SW.Combobox(cmbItemCategory.Text), CboMatType.Text, TxtSp1.Text, TxtSp2.Text, TxtSp3.Text, TxtSp4.Text,
                TxtSp5.Text, TxtSp6.Text, TxtSp7.Text, TxtSp8.Text, TxtSp9.Text, TxtDensity.Text, TxtWghtMtr.Text, TxtLandCost.Text, standard, grade,
                TxtMinStk.Text, TxtType.Text, strShConvto, TxtWght.Text, TxtCustPartNo.Text, DtAllocate2, UplodeFile, txtpurchaseUom.Text, TxtConversionNorms.Text,
                ItemNameFlag, TxtCalculateWeight1.Text, TxtCalculateWeight2.Text, CmbCategory.Text, CmbValuation.Text, TxtWareHouseCode.Text, CmbSalesType.Text, txtAccountLedger.Text,
                TxtSquaremetre.Text, DtAllocate3,
                CmbLotNo.Text, TxtCustRev.Text, Checknpd, TxtLocation.Text, TxtNofoBag.Text, TxtNoOfBin.Text, ChkApproved,
                CmbMatType.Text, TxtColor.Text, TxtInternationalStandard.Text, TxtFile1.Text, TxtFile2.Text, TxtFile3.Text, DtAllocate5, chkToler, TxtCostCenter.Text,
                TxtCartBox.Text, TxtLayer.Text, TxtPeCover.Text, TxtReq.Text, TxtMake.Text, TxtDrwRevNo.Text,
                Convert.ToDateTime(TxtDrwRevDt.Text), TxtAttach.Text, ChkDrwRev, CmpTestCerti.Text, TxtLeadTime.Text, TxtExpiryDays.Text, ChkLaser);

               // dt4 = SelectDrawing(TxtItemcode.Text, TxtDrwRevNo.Text, TxtDrwRevDt, TxtAttach, "", FlagType);
            }
            else
            {
                if (chkRev.Checked == false)
                {
                    MainCode1 = SW.SWGetTblFld("MainCode", "Tbl_ItemHd", "ItemCode", TxtItemcode.Text, "", "", "", "");
                }

                if (CmbStd.SelectedValue.ToString() == "" || CmbStd.SelectedValue.ToString() == null)
                {
                    standard = "0";
                }
                else
                {
                    standard = CmbStd.SelectedValue.ToString();
                }
                if (CmbStd.Text != "Select")
                {
                    if (!string.IsNullOrEmpty(TxtGrade.Text))
                    {
                        if (TxtGrade.SelectedValue.ToString() == "" || TxtGrade.SelectedValue.ToString() == null)
                        {
                            grade = "0";
                        }
                        else
                        {
                            grade = TxtGrade.SelectedValue.ToString();
                        }
                    }
                }
                else
                {
                    grade = "";
                }
                string ChkApproved1 = "";
                if (ChkApproval.Checked == true)
                {
                    ChkApproved1 = "1";
                }
                else
                {
                    ChkApproved1 = "0";
                }
                DtAllocate5 = DtData5;
                dt = BL.ItemDetails(TxtMainGrpCode.Text, TxtSubGrpCode.Text, items, TxtItemName.Text, TxtUom.Text, TxtCost.Text, TxtMinQty.Text, TxtMaxQty.Text,
                TxtComName.Text, TxtTarNo.Text, SW.Combobox(CobExDuty.Text), SW.Combobox(CobTax.Text), SWOT_MFG.MdlAuto.StrUserName,
                (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), FlagType, TxtItemcode.Text.Substring(TxtItemcode.Text.Length - 7, 4), Alphachk1, Alphachk2, TxtReason.Text,
                ChkRevFlag, RevisionNo, txtRevDate.Text, MainCode1, SW.Combobox(cmbserial.Text), TxtBrandName.Text, TxtProductSeries.Text, TxtModel.Text, TxtReorder.Text,
                TxtMinOreder.Text, TxtWatts.Text, TxtVoltage.Text, SW.Combobox(CmbBom.Text), DtAllocate, TxtClass.Text, SW.Combobox(CmbClassification.Text),
                SW.Combobox(CmbItemType.Text), SW.Combobox(CmbImport.Text), SW.Combobox(CmbMould.Text), TxtHeight.Text, TxtWeight.Text, TxtThick.Text, TxtColour.Text,
                TxtDrawingNo.Text, TxtMinIssue.Text, TxtMaxIssue.Text, TxtMinUom.Text, TxtMaxUom.Text, chkissue, Inactivate, Inspection, ChkConv, txtConversionUom.Text,
                SW.Combobox(cmbItemCategory.Text), CboMatType.Text, TxtSp1.Text, TxtSp2.Text, TxtSp3.Text, TxtSp4.Text, TxtSp5.Text, TxtSp6.Text, TxtSp7.Text, TxtSp8.Text,
                TxtSp9.Text, TxtDensity.Text, TxtWghtMtr.Text, TxtLandCost.Text, standard, grade, TxtMinStk.Text, TxtType.Text, strShConvto, TxtWght.Text,
                TxtCustPartNo.Text, DtAllocate2, UplodeFile, txtpurchaseUom.Text, TxtConversionNorms.Text, ItemNameFlag, TxtCalculateWeight1.Text, TxtCalculateWeight2.Text,
                CmbCategory.Text, CmbValuation.Text, TxtWareHouseCode.Text, CmbSalesType.Text, txtAccountLedger.Text, TxtSquaremetre.Text, DtAllocate3, CmbLotNo.Text,
                TxtCustRev.Text, Checknpd, TxtLocation.Text, TxtNofoBag.Text, TxtNoOfBin.Text, ChkApproved1, CmbMatType.Text, TxtColor.Text, TxtInternationalStandard.Text,
                 TxtFile1.Text, TxtFile2.Text, TxtFile3.Text, DtAllocate5, chkToler, TxtCostCenter.Text, TxtCartBox.Text, TxtLayer.Text, TxtPeCover.Text, TxtReq.Text, TxtMake.Text,
                 TxtDrwRevNo.Text, Convert.ToDateTime(TxtDrwRevDt.Text), TxtAttach.Text, ChkDrwRev, CmpTestCerti.Text, TxtLeadTime.Text, TxtExpiryDays.Text, ChkLaser);
            }
            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                UpdateCustPart = "";
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Purchase", "Item Master");
                SW.SWFormButtonStatus(this, "Save");
                if (MdlAuto.StrAdd == "0")
                {
                    BtnSubmit.Enabled = false;
                }
                else
                {
                    BtnSubmit.Enabled = true;
                }
                BtnSubmit.Text = "&Submit";
                StrAction = "Save";
                //FillGrid();
                chkRev.Visible = false;
                chkRev.Checked = false;
                LblReason.Visible = false;
                TxtReason.Visible = false;
                TxtMaingroup.Focus();
                TxtItemcode.Clear();
                TxtReason.Clear();
                DtData5.Rows.Clear();
                Digit();
                cmbItemCategory.SelectedIndex = -1; CmbClassification.SelectedIndex = -1;
                CmbItemType.SelectedIndex = -1; CmbImport.SelectedIndex = -1; CmbMould.SelectedIndex = -1;
                CobExDuty.SelectedIndex = -1; CobTax.SelectedIndex = -1; cmbserial.SelectedIndex = -1;
                CmbBom.SelectedIndex = -1;
                GrdflxEqualItem.Rows.Count = 1;
                GrdflxEqualItem.Rows.Count = 2;
                FlexWorkCenter.Rows.Count = 1;
                FlexWorkCenter.Rows.Count = 2;
                CmbClassification.SelectedIndex = 0;
                cmbItemCategory.SelectedIndex = 0;
                CmpTestCerti.SelectedIndex = 0;
                CmbItemType.SelectedIndex = 0; CmbImport.SelectedIndex = 0; //CmbMould.SelectedIndex = 0;
                CobExDuty.SelectedIndex = 0; CobTax.SelectedIndex = 0; cmbserial.SelectedIndex = 2;
                CmbBom.SelectedIndex = 0;
                //CboMatType.SelectedIndex = 0;
                //CmbMatType.SelectedIndex = 0;
                CboMatType.SelectedIndex = -1;
                CmbMatType.SelectedIndex = -1;
               // CboMatType.Visible = true;
                TxtType.SelectedIndex = 0;
                CmbStd.SelectedIndex = 0;
                CmbSalesType.SelectedIndex = -1;
                CmbLotNo.SelectedIndex = -1;
                //CboMatType.Visible = true;
                TxtSp1.Clear();
                TxtSp2.Clear();
                TxtSp3.Clear();
                TxtSp4.Clear();
                TxtSp5.Clear();
                TxtSp6.Clear();
                TxtSp7.Clear();
                TxtSp8.Clear();
                TxtSp9.Clear();
                TxtNofoBag.Clear();
                TxtNoOfBin.Clear();
                TxtFile1.Clear();
                TxtFile2.Clear();
                TxtFile3.Clear();
                Digit();
                OptCutBit.Checked = false;
                OptBlank.Checked = false;
                FillGrid();
                if (CboMatType.Text != "")
                {
                    TxtDensity.Text = "7.85";
                }
                else
                {
                    TxtDensity.Text = "0.00";
                }
                cmpinspReq.SelectedIndex = 0;
                CmbValuation.SelectedIndex = 0;
                TxtDrwRevNo.Clear();
                TxtAttach.Clear();
                string Date1 = SW.SWDateNow().ToString("hh:mm:ss");
                TxtDrwRevDt.Text = Convert.ToDateTime(DTP3.Text).ToString("dd/MM/yyyy") + " " + Date1;
                ChkRevNo.Visible = false;
                TxtDrwRevNo.ReadOnly = false;
                if (ApproveItemNew != "")
                {
                    this.Refresh();
                    SW.SWFormButtonStatus(this, "Exit");
                    ApproveItemNew = "";
                    FrmItemApproval ItemApproval = new FrmItemApproval();
                    ItemApproval.Dock = DockStyle.None;
                    ItemApproval.Location = new Point(1, 0);
                    ItemApproval.StartPosition = FormStartPosition.CenterParent;
                    ItemApproval.BringToFront();
                    ItemApproval.ShowDialog();
                }

               // ChkRevNo.Checked = false;
                //TxtDrwRevNo.ReadOnly = true;
                //if (MdlAuto.ItemApproval == 1)
                //{
                //    this.Refresh();
                //    this.Close();

                //    FrmItemApproval Item = new FrmItemApproval();
                //    Item.Dock = DockStyle.None;
                //    Item.Location = new Point(1, 0);
                //    Item.StartPosition = FormStartPosition.CenterParent;
                //    Item.BringToFront();
                //    Item.Show();
                //}
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
            SW.ApplicationLog("1/Item Details/InsertTable/16");
        }

        public void displaydttable(String ItemCode, String Type)
        {
            SW.ApplicationLog("1/Item Details/displaydttable/15");
            DataTable dt = new DataTable();
            dt = BL.SelectItemDetails(ItemCode, "LocationName", "", "", "", "", "");
            GrdLocation1.Rows.Count = 1;
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdLocation1.Rows.Add();
                    GrdLocation1[i + 1, 1] = dt.Rows[i]["LocationCode"].ToString();
                    GrdLocation1[i + 1, 2] = dt.Rows[i]["LocationName"].ToString();
                    if (Convert.ToInt32(dt.Rows[i]["Applicable"]) == 1)
                    {
                        GrdLocation1[i + 1, 3] = true;
                    }
                    else
                    {
                        GrdLocation1[i + 1, 3] = false;
                    }
                }
            }
            SW.SWRowHeaderNocomp(GrdLocation1);
            SW.ApplicationLog("1/Item Details/displaydttable/16");
        }

        public void DisplayDtTable1(String ItemCode, String Type)
        {

            DataTable dt = new DataTable();
            DtData5.Clear();
            GrdFeasibilityRev.RowCount = 1;
            dt = BL.SelectItemDetails(ItemCode, "Update", "", "", "", "", "");
            int row = dt.Rows.Count;
            if (row > 0)
            {
                //for (int i = 0; i <= dt.Rows.Count - 1; i++)
                //{
                //    GrdFeasibilityRev.Rows.Add();
                //    TxtInnerPartCode.Text = dt.Rows[i]["ItemCode"].ToString();
                //    TxtInnerPartName.Text = dt.Rows[i]["ItemName"].ToString();
                  
                //    GrdFeasibilityRev.Rows[i].Cells[0].Value = dt.Rows[i]["DocNo"].ToString();
                //    GrdFeasibilityRev.Rows[i].Cells[1].Value = dt.Rows[i]["DocName"].ToString();
                //    GrdFeasibilityRev.Rows[i].Cells[4].Value = dt.Rows[i]["DocUpload"].ToString();
                //    i += 1;

                //}
                DtData5 = dt.Copy();
            }
            SW.SWRowHeaderNo(GrdFeasibilityRev);


        }

        public void displayEqulaItem(String ItemCode, String Type)
        {
            SW.ApplicationLog("1/Item Details/displayEqulaItem/15");
            DataTable dt = new DataTable();
            dt = BL.SelectItemDetails(ItemCode, "EqualItem", "", "", "", "", "");
            GrdflxEqualItem.Rows.Count = 1;
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdflxEqualItem.Rows.Add();
                    GrdflxEqualItem[GrdflxEqualItem.Rows.Count - 1, 1] = dt.Rows[i]["EqualItemCode"].ToString();
                    GrdflxEqualItem[GrdflxEqualItem.Rows.Count - 1, 2] = dt.Rows[i]["ItemName"].ToString();
                    GrdflxEqualItem[GrdflxEqualItem.Rows.Count - 1, 3] = dt.Rows[i]["UOM"].ToString();
                }
            }
            else
            {
                GrdflxEqualItem.Rows.Add();
            }
            SW.ApplicationLog("1/Item Details/displayEqulaItem/16");
        }

        public void displayWorkCenter(String ItemCode, String Type)
        {
            SW.ApplicationLog("1/Item Details/displayEqulaItem/15");
            DataTable dt = new DataTable();
            dt = BL.SelectItemDetails(ItemCode, "WorkCenter", "", "", "", "", "");
            FlexWorkCenter.Rows.Count = 1;
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    FlexWorkCenter.Rows.Add();
                    FlexWorkCenter[i+1 , 1] = dt.Rows[i]["WorkcenterCode"].ToString();
                    FlexWorkCenter[i + 1, 2] = SW.SWGet_Name("WorkCenterName", "tbl_workcenter", "WorkCenterCode", dt.Rows[i]["WorkcenterCode"].ToString());
                    if (Convert.ToInt32(dt.Rows[i]["MainStore"]) == 1)
                    {
                        FlexWorkCenter[i+1 , 3] = true;
                    }
                    else
                    {
                        FlexWorkCenter[i+1 , 3] = false;
                    }
                }
            }
            else
            {
                FlexWorkCenter.Rows.Add();
            }
            SW.ApplicationLog("1/Item Details/displayEqulaItem/16");
        }



        public void DisplayHeaderTable(String ItemCode, String Type)
        {
            SW.ApplicationLog("1/Item Details/DisplayHeaderTable/15");
            DataTable dt = new DataTable();
            dt = BL.SelectItemDetails(ItemCode, "SelectHd", "", "", "", "", "");
            if (dt.Rows.Count > 0)
            {
                TxtMainGrpCode.Text = dt.Rows[0]["MainGroup"].ToString();
                TxtMaingroup.Text = SW.SWGet_Name("MainGroupName", "Tbl_MainGroup", "MainGroupCode", TxtMainGrpCode.Text);
                TxtSubGrpCode.Text = dt.Rows[0]["SubGroup"].ToString();
                TxtSubGroup.Text = SW.SWGet_NameTwo("SubGroupName", "Tbl_ItemSubGroup", "SubGroupCode", TxtSubGrpCode.Text, "MainGroupCode", TxtMainGrpCode.Text);
                TxtItemcode.Text = dt.Rows[0]["ItemCode"].ToString();
                TxtItemName.Text = dt.Rows[0]["ItemName"].ToString();
                TxtUom.Text = dt.Rows[0]["UOM"].ToString();
                TxtCost.Text = dt.Rows[0]["Cost"].ToString();
                TxtMinQty.Text = dt.Rows[0]["MinStockQty"].ToString();
                TxtMaxQty.Text = dt.Rows[0]["MaxStockQty"].ToString();
                TxtComName.Text = dt.Rows[0]["CommodityName"].ToString();
                TxtTarNo.Text = dt.Rows[0]["TariffNo"].ToString();
                CobExDuty.Text = SW.ComboboxEdit(dt.Rows[0]["ExciseDuty"].ToString());
                CobTax.Text = SW.ComboboxEdit(dt.Rows[0]["Tax"].ToString());
                TxtProductSeries.Text = dt.Rows[0]["ProductSeries"].ToString();
                TxtGrade.Text = dt.Rows[0]["BrandName"].ToString();
                TxtModel.Text = dt.Rows[0]["Model"].ToString();
                cmbserial.Text = SW.ComboboxEdit(dt.Rows[0]["SerialNoApplicable"].ToString());
                TxtReason.Text = dt.Rows[0]["Reason"].ToString();
                TxtReorder.Text = dt.Rows[0]["ReLevelQty"].ToString();
                TxtMinOreder.Text = dt.Rows[0]["MinOrderQty"].ToString();
                TxtWatts.Text = dt.Rows[0]["Watts"].ToString();
                TxtVoltage.Text = dt.Rows[0]["Voltage"].ToString();
                CmbBom.Text = SW.ComboboxEdit(dt.Rows[0]["BomApplicable"].ToString());
                TxtClass.Text = dt.Rows[0]["Class"].ToString();
                CmbClassification.Text = SW.ComboboxEdit(dt.Rows[0]["Classification"].ToString());
                TxtThick.Text = dt.Rows[0]["Thickness"].ToString();
                TxtWeight.Text = dt.Rows[0]["Weights"].ToString();
                TxtHeight.Text = dt.Rows[0]["Height"].ToString();
                CmbImport.Text = SW.ComboboxEdit(dt.Rows[0]["ImportItems"].ToString());
                CmbItemType.Text = SW.ComboboxEdit(dt.Rows[0]["ItemType"].ToString());
                CmbMould.Text = SW.ComboboxEdit(dt.Rows[0]["MouldItems"].ToString());
                TxtColour.Text = dt.Rows[0]["Colour"].ToString();
                TxtDrawingNo.Text = dt.Rows[0]["DrawingNo"].ToString();
                TxtMinIssue.Text = dt.Rows[0]["MinimumIssue"].ToString();
                TxtMaxIssue.Text = dt.Rows[0]["MaximumIssue"].ToString(); 
                TxtMinUom.Text = dt.Rows[0]["minUom"].ToString();
                TxtMaxUom.Text = dt.Rows[0]["MaxUom"].ToString();
                TxtMake.Text = dt.Rows[0]["Make"].ToString();
                cmbItemCategory.Text = SW.ComboboxEdit(dt.Rows[0]["ItemCategory"].ToString());
                if (Convert.ToInt32(dt.Rows[0]["ChkIsssue"]) == 1)
                {
                    ChkBulkIssue.Checked = true;
                }
                else
                {
                    ChkBulkIssue.Checked = false;

                }
                if (Convert.ToInt32(dt.Rows[0]["NPD"]) == 1)
                {
                    chknpd.Checked = true;
                }
                else
                {
                    chknpd.Checked = false;

                }
                if (Convert.ToInt32(dt.Rows[0]["Inactivate"]) == 1)
                {
                    ChkDeactivate.Checked = true;
                }
                else
                {
                    ChkDeactivate.Checked = false;

                }
                if (Convert.ToInt32(dt.Rows[0]["ToleranceApplicable"]) == 1)
                {
                    ChkTolerance.Checked = true;
                }
                else
                {
                    ChkTolerance.Checked = false;

                }
                
                if (Convert.ToInt32(dt.Rows[0]["Inspection"]) == 1)
                {
                    cmpinspReq.Text = "YES";
                }
                else
                {
                    cmpinspReq.Text = "NO";

                }
                if (Convert.ToInt32(dt.Rows[0]["ChkConvUom"]) == 1)
                {
                    chkConvUom.Checked = true;
                    txtConversionUom.Text = dt.Rows[0]["ConvUom"].ToString();
                }
                else
                {
                    chkConvUom.Checked = false;

                }

                //if (Convert.ToInt32(dt.Rows[0]["ChkLaser"]) == 1)
                //{
                //    ChLaser.Checked = true;
                   
                //}
                //else
                //{
                //    ChLaser.Checked = false;

                //}
                if (dt.Rows[0]["ChkLaser"] != DBNull.Value && Convert.ToInt32(dt.Rows[0]["ChkLaser"]) == 1)
                {
                    ChLaser.Checked = true;
                }
                else
                {
                    ChLaser.Checked = false;
                }

               
                CboMatType.Text = dt.Rows[0]["ItemShape"].ToString();
                CmbMatType.Text = dt.Rows[0]["MaterialType"].ToString();
                TxtColor.Text = dt.Rows[0]["ColorCode"].ToString();
                TxtColorName.Text=SW.SWGet_MaxName("ColorName","Tbl_Color","ColorCode",dt.Rows[0]["ColorCode"].ToString());
                TxtInternationalStandard.Text = dt.Rows[0]["InternationalStandard"].ToString();
                TxtSp1.Text = dt.Rows[0]["Sp1"].ToString();
                TxtSp2.Text = dt.Rows[0]["Sp2"].ToString();
                TxtSp3.Text = dt.Rows[0]["Sp3"].ToString();
                TxtSp4.Text = dt.Rows[0]["Sp4"].ToString();
                TxtSp5.Text = dt.Rows[0]["Sp5"].ToString();
                TxtSp6.Text = dt.Rows[0]["Sp6"].ToString();
                TxtSp7.Text = dt.Rows[0]["Sp7"].ToString();
                TxtSp8.Text = dt.Rows[0]["Sp8"].ToString();
                TxtSp9.Text = dt.Rows[0]["Sp9"].ToString();
                if (dt.Rows[0]["Standard"].ToString() == "" || dt.Rows[0]["Standard"].ToString() == null)
                    CmbStd.SelectedValue = 0;
                else
                    CmbStd.SelectedValue = dt.Rows[0]["Standard"].ToString();
                TxtCalculateWeight1.Text = dt.Rows[0]["WeightPlus"].ToString();
                TxtCalculateWeight2.Text = dt.Rows[0]["WeightMinus"].ToString();

                bindGradeDrop(CmbStd.SelectedValue.ToString());
                if (dt.Rows[0]["Grade"].ToString() == "" || dt.Rows[0]["Grade"].ToString() == null)
                    TxtGrade.SelectedValue = 0;
                else
                    TxtGrade.SelectedValue = dt.Rows[0]["Grade"].ToString();
                TxtType.Text = dt.Rows[0]["MatClass"].ToString();
                TxtDensity.Text = dt.Rows[0]["Density"].ToString();
                TxtWghtMtr.Text = dt.Rows[0]["WeightMtr"].ToString();
                TxtWght.Text = dt.Rows[0]["WeightQty"].ToString();
                TxtLandCost.Text = dt.Rows[0]["LandCost"].ToString();
                if (dt.Rows[0]["Sconv"].ToString() == "Cut Bit")
                {
                    OptCutBit.Checked = true;
                }
                else if (dt.Rows[0]["Sconv"].ToString() == "Blank")
                {
                    OptBlank.Checked = true;
                }
                else
                {
                    optgraninflow.Checked = true;
                }
                UpdateCustPart = dt.Rows[0]["CustomerPartNo"].ToString();
                TxtCustPartNo.Text = dt.Rows[0]["CustomerPartNo"].ToString();
                TxtDrawingNoPath.Text = dt.Rows[0]["DrawingNoPath"].ToString();
                txtRevNo.Text = dt.Rows[0]["RevNo"].ToString();
                txtpurchaseUom.Text = dt.Rows[0]["PurchaseUOM"].ToString();
                TxtConversionNorms.Text = dt.Rows[0]["ConversionNorms"].ToString();
                Category();
                CmbCategory.Text = dt.Rows[0]["Category"].ToString();
                CmbValuation.Text = dt.Rows[0]["Valuation"].ToString();
                TxtWareHouseCode.Text = dt.Rows[0]["WorkCenter"].ToString();
                TxtWarehouseName.Text = SW.SWGet_Name("WorkCenterName","Tbl_WorkCenter", "WorkCenterCode", TxtWareHouseCode.Text);
                CmbSalesType.Text = dt.Rows[0]["SalesType"].ToString();
                txtAccountLedger.Text = dt.Rows[0]["AccountLedger"].ToString();
                txtaccountName.Text = SW.SWGet_Name("AccName", "Tbl_Account", "AccCode", dt.Rows[0]["AccountLedger"].ToString());
                TxtSquaremetre.Text = dt.Rows[0]["SquareMetre"].ToString();
                CmbLotNo.Text = dt.Rows[0]["LotNoRequired"].ToString();
                TxtCustRev.Text = dt.Rows[0]["CustomerRevNo"].ToString();
                TxtLocation.Text = dt.Rows[0]["Location"].ToString();
                TxtNofoBag.Text = dt.Rows[0]["NoOfBag"].ToString();
                TxtNoOfBin.Text = dt.Rows[0]["NoOfBin"].ToString();
                TxtFile1.Text = dt.Rows[0]["Filepath"].ToString();
                  TxtFile2.Text  = dt.Rows[0]["Filepath1"].ToString();
                  TxtFile3.Text = dt.Rows[0]["Filepath2"].ToString();
                  TxtCostCenter.Text = dt.Rows[0]["CostCenter"].ToString();
                  TxtCartBox.Text = dt.Rows[0]["CarttonBox"].ToString();
                  TxtLayer.Text = dt.Rows[0]["NoOfLayer"].ToString();
                  TxtPeCover.Text = dt.Rows[0]["PESize"].ToString();
                  TxtReq.Text = dt.Rows[0]["Requirements"].ToString();
                  CmpTestCerti.Text = dt.Rows[0]["TestCertificate"].ToString();
                  TxtLeadTime.Text = dt.Rows[0]["LeadTime"].ToString();
                  TxtExpiryDays.Text = dt.Rows[0]["ExpiryDays"].ToString();
            }
            SW.ApplicationLog("1/Item Details/DisplayHeaderTable/16");
        }





        public void DisplayHeaderTable1(String ItemCode, String Type)
        {
            SW.ApplicationLog("1/Item Details/DisplayHeaderTable/15");
            DataTable dt = new DataTable();
            dt = BL.SelectItemDetails(ItemCode, "DrawRevNo", "", "", "", "", "");
            if (dt.Rows.Count > 0)
            {
                TxtDrwRevNo.Text = dt.Rows[0]["DrawingRevNo"].ToString();
                TxtDrwRevDt.Text = dt.Rows[0]["RevDate"].ToString();
                TxtAttach.Text = dt.Rows[0]["AttchFile"].ToString();
            }
            SW.ApplicationLog("1/Item Details/DisplayHeaderTable/16");
        }


        private void FillLocation()
        {
            SW.ApplicationLog("1/Item Details/FillLocation/15");
            GrdLocation1.Rows.Count = 1;
            dt = BL.SelectItemDetails("", "Location", "", "", "", "", "");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdLocation1.Rows.Add();
                    GrdLocation1[GrdLocation1.Rows.Count - 1, 1] = dt.Rows[i]["LocationCode"].ToString();
                    GrdLocation1[GrdLocation1.Rows.Count - 1, 2] = dt.Rows[i]["LocationName"].ToString();
                    GrdLocation1[GrdLocation1.Rows.Count - 1, 3] = false;
                }
            }
            SW.SWRowHeaderNocomp(GrdLocation1);
            SW.ApplicationLog("1/Item Details/FillLocation/16");

        }

        private void FrmVendor_FormClosing(object sender, FormClosingEventArgs e)
        {
            SW.FormClosing(e);
            e.Cancel = true;
            SW.SetFunctionalrights("Purchase", "Item Master");
            //BtnCancel_Click("Cancel", e);
            SW.SWFormButtonStatus(this, "Exit");
            if (MdlAuto.StrAdd == "0")
            {
                BtnSubmit.Enabled = false;
            }
            else
            {
                BtnSubmit.Enabled = true;
            }


        }

        private void TxtSSupplierCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Product");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemDetails");
            FrmV.ShowDialog(this);
        }

        private void TxtSSupplierCode_Enter(object sender, EventArgs e)
        {
            //LblEditF1.Visible = true;
            SW.VisibleF1Hlp(TxtSItemName, LblEditF1, 0);
        }

        private void TxtSSupplierCode_Leave(object sender, EventArgs e)
        {
            LblEditF1.Visible = false;
        }

        private void TxtSSupplierCode_KeyDown(object sender, KeyEventArgs e)
        {

            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Product");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemDetails");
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

        private void TxtSSupplierCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Back)
            {
                Callsearch("Product");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemDetails");
                FrmV.ShowDialog(this);
            }
            else
            {
                TxtSCategory.Clear();
                TxtSItemName.Clear();
                e.Handled = true;
            }
        }

        private void TxtSSupplierCode_TextChanged(object sender, EventArgs e)
        {

        }


        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            SW.ApplicationLog("1/Item Details/BtnSubmit_Click/15");
            if (BtnSubmit.Text == "&Submit")
            {
                StrAction = "Save";
            }
            else
            {
                StrAction = "Update";
            }

            if (TxtMaingroup.Text == "")
            {
                MessageBox.Show("Main group should not be empty");
                TbCtrlVender1.SelectedTab = ProductDetails;
                TxtMaingroup.Focus();
                return;
            }
            if (TxtSubGroup.Text == "")
            {
                MessageBox.Show("Sub group should not be empty");
                TbCtrlVender1.SelectedTab = ProductDetails;
                TxtSubGroup.Focus();
                return;
            }
            if (CmbCategory.Text == "Raw Material" && CmbMatType.Text == "Metal")
            {
                if (CboMatType.Text == "")
                {
                    MessageBox.Show("Material Shape Should Not be Empty", SW.strCompanyName);
                    return;
                }              
                
                
            }
            //if (TxtItemName.Text.Trim() == "")
            //{
            //    MessageBox.Show("Item Name should not be empty");
            //    TbCtrlVender1.SelectedTab = ProductDetails;
            //    TxtItemName.Focus();
            //    return;
            //}
            if (TxtUom.Text == "")
            {
                MessageBox.Show("UOM should not be empty");
                TbCtrlVender1.SelectedTab = ProductDetails;
                TxtUom.Focus();
                return;
            }
            if (txtpurchaseUom.Text == "")
            {
                MessageBox.Show("Purchase Uom should not be empty");
                TbCtrlVender1.SelectedTab = ProductDetails;
                txtpurchaseUom.Focus();
                return;
            }
            //if (Convert.ToBoolean(FlexWorkCenter[k, 3]) == true)
            //{
            //}

            //if (TxtBrandName.Text.Trim() == "")
            //{
            //    MessageBox.Show("Brand Name should not be empty");
            //    TbCtrlVender1.SelectedTab = ProductDetails;
            //    TxtBrandName.Focus();
            //    return;
            //}
            if (cmbserial.Text == "Select")
            {
                MessageBox.Show("Serial No Applicable should not be empty");
                TbCtrlVender1.SelectedTab = ProductDetails;
                cmbserial.Focus();
                return;
            }
            if (CmbCategory.Text == "")
            {
                MessageBox.Show("Category should not be empty");
                TbCtrlVender1.SelectedTab = ProductDetails;
                CmbCategory.Focus();
                return;
            }
            if (TxtTarNo.Text == "")
            {
                MessageBox.Show("HSN NO should not be empty");
                TbCtrlVender1.SelectedTab = tabPage1;
                TxtTarNo.Focus();
                return;
            }
            if (chkRev.Checked == true && TxtReason.Text == "")
            {
                MessageBox.Show("Reason should not be empty");
                TbCtrlVender1.SelectedTab = ProductDetails;
                TxtReason.Focus();
                return;
            }            
            if (chkConvUom.Checked == true)
            {
                if (txtConversionUom.Text == "")
                {
                    MessageBox.Show("conversion uom should not be empty");
                    TbCtrlVender1.SelectedTab = ProductDetails;
                    txtConversionUom.Focus();
                    return;
                }
            }
            //if(FlexWorkCenter.Rows

            if (SW.ValidateForm(this))
            {
                if (SW.ChkReverseData("This Item Code", "Tbl_ItemApproval", "ItemCode", TxtItemcode.Text, "", "", "Item Approval"))
                {

                }
                ItemNameFlag = "0";
                if (StrAction == "Save" && TxtMainGrpCode.Text.ToUpper() == "RM")
                {
                    if (MessageBox.Show("Do you want to keep same item name", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        ItemNameFlag = "1";
                    }
                }

                ////if (workcenter() == false)
                ////{
                ////    MessageBox.Show("Only One MainStore can be mapped for WorkCenter",SW.strCompanyName);
                ////    return;
                ////}

                if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    ChangeRecord(StrAction);
                    AutoComplete();
                    //TxtBrandName.Text = "Vidiem";
                    FillLocation();
                    GrpRev.Visible = false;
                    LblMaxIss.Visible = false;
                    LblMinIss.Visible = false;
                    TxtMinIssue.Visible = false;
                    TxtMinUom.Visible = false;
                    TxtMaxIssue.Visible = false;
                    TxtMaxUom.Visible = false;
                    chkConvUom.Checked = false;
                    txtConversionUom.Visible = false;
                    TxtCartBox.Clear();
                    TxtLayer.Clear();
                    TxtPeCover.Clear();
                    TxtReq.Clear();
                    TxtMake.Clear();
                }
            }
            SW.ApplicationLog("1/Item Details/BtnSubmit_Click/16");
        }


        private void BtnCancel_Click(object sender, EventArgs e)
        {
            SW.ApplicationLog("1/Item Details/BtnCancel_Click/15");
            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                UpdateCustPart = "";
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Purchase", "Item Master");
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                if (MdlAuto.StrAdd == "0")
                {
                    BtnSubmit.Enabled = false;
                }
                else
                {
                    BtnSubmit.Enabled = true;
                }


                BtnSubmit.Text = "&Submit";
                StrAction = "Save";
                chkRev.Visible = false;
                chkRev.Checked = false;
                LblReason.Visible = false;
                TxtReason.Visible = false;
                TxtMaingroup.Focus();
                //TxtBrandName.Text = "Vidiem";
                FillLocation();
                Digit();
                GrpRev.Visible = false;

                LblMaxIss.Visible = false;
                LblMinIss.Visible = false;
                TxtMinIssue.Visible = false;
                TxtMinUom.Visible = false;
                TxtMaxIssue.Visible = false;
                TxtMaxUom.Visible = false;
                chkConvUom.Checked = false;
                txtConversionUom.Visible = false;
                cmbItemCategory.SelectedIndex = -1;
                DtData5.Rows.Clear();
                GrdflxEqualItem.Rows.Count = 1;
                GrdflxEqualItem.Rows.Count = 2;
                FlexWorkCenter.Rows.Count = 1;
                FlexWorkCenter.Rows.Count = 2;
                CmbSalesType.SelectedIndex = -1;
                TxtItemcode.Clear();
                CmpTestCerti.SelectedIndex = 0;
                CmbClassification.SelectedIndex = 0;
                cmbItemCategory.SelectedIndex = 0;
                CmbItemType.SelectedIndex = 0; CmbImport.SelectedIndex = 0; CmbMould.SelectedIndex = 0;
                CobExDuty.SelectedIndex = 0; CobTax.SelectedIndex = 0; cmbserial.SelectedIndex = 2;
                CmbBom.SelectedIndex = 0;
                CboMatType.SelectedIndex = -1;
                CmbMatType.SelectedIndex = -1;
                TxtType.SelectedIndex = 0;
                CmbStd.SelectedIndex = 0;
                TxtSp1.Clear();
                TxtSp2.Clear();
                TxtSp3.Clear();
                TxtSp4.Clear();
                TxtSp5.Clear();
                TxtSp6.Clear();
                TxtSp7.Clear();
                TxtSp8.Clear();
                TxtSp9.Clear();
                TxtNofoBag.Clear();
                TxtNoOfBin.Clear();
                TxtMake.Clear();
                Digit();
                OptCutBit.Checked = false;
                OptBlank.Checked = false;
                SW.ApplicationLog("1/Item Details/BtnCancel_Click/16");
                //TxtDensity.Text = "7.85";
                cmpinspReq.SelectedIndex = 0;
                CmbValuation.SelectedIndex = 0;
                TxtDrwRevNo.Clear();
                TxtAttach.Clear();
                string Date1 = SW.SWDateNow().ToString("hh:mm:ss");
                TxtDrwRevDt.Text = Convert.ToDateTime(DTP3.Text).ToString("dd/MM/yyyy") + " " + Date1;
                ChkRevNo.Visible = false;
                //ChkRevNo.Checked = false;
            }
        }

        public void AutoComplete()
        {
            SW.ApplicationLog("1/Item Details/AutoComplete/15");
            DataTable dt = new DataTable();
            dt = BL.SelectItemDetails("", "AutoCompleteBrandname", "", "", "", "", "");
            if (dt.Rows.Count > 0)
            {
                SW.SWSetAutoCompleteTextBox(TxtBrandName, dt);
            }

            DataTable dt1 = new DataTable();
            dt1 = BL.SelectItemDetails("", "AutoCompleteItamName", "", "", "", "", "");
            if (dt1.Rows.Count > 0)
            {
                SW.SWSetAutoCompleteTextBox(TxtItemName, dt1);
            }

            DataTable dt2 = new DataTable();
            dt2 = BL.SelectItemDetails("", "AutoCompleteModel", "", "", "", "", "");
            if (dt2.Rows.Count > 0)
            {
                SW.SWSetAutoCompleteTextBox(TxtModel, dt2);
            }
            SW.ApplicationLog("1/Item Details/AutoComplete/16");

        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {

            TxtSCategory.Clear();
            TxtSItemName.Clear();
            TxtfMaingroupCode.Clear();
            TxtfMaingroupName.Clear();
            TxtFilterCustomerNo.Clear();
            TxtfSubgroupName.Clear();
            TxtfSubgroupCode.Clear();
            FillGrid1();
        }

        private void FillGrid()
        {
            SW.ApplicationLog("1/Item Details/FillGrid/15");

            //GrdItemDetails.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.SelectItemDetails("", "Fill", "", "", "", TxtPageNo.Text, CmbPageSize.Text);
            if (dt.Rows.Count > 0)
            {
                //for (int i = 0; i < dt.Rows.Count; i++)
                //{

                //    GrdItemDetails.Rows.Add();
                //    GrdItemDetails[i + 1, 0] = dt.Rows[i]["RowNumber"].ToString();
                //    GrdItemDetails[i + 1, 1] = dt.Rows[i]["ItemCode"].ToString();
                //    GrdItemDetails[i + 1, 2] = dt.Rows[i]["CustomerPartNo"].ToString();
                //    GrdItemDetails[i + 1, 3] = dt.Rows[i]["ItemName"].ToString();
                //}
                GrdItemDetails.DataSource = dt;
                SW.SWRowHeaderNocomp(GrdItemDetails);  
            }
            else
            {
                GrdItemDetails.DataSource = dt;
                GrdItemDetails.Refresh();
            }

            SW.ApplicationLog("1/Item Details/FillGrid/16");

        }
        private void FillGrid1()
        {
            SW.ApplicationLog("1/Item Details/FillGrid/15");

           // GrdItemDetails.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.SelectItemDetails("", "Fill1", "", "", "", "", "");
            if (dt.Rows.Count > 0)
            {
                //for (int i = 0; i < dt.Rows.Count; i++)
                //{

                //    GrdItemDetails.Rows.Add();
                //    GrdItemDetails[i + 1, 1] = dt.Rows[i]["ItemCode"].ToString();
                //    GrdItemDetails[i + 1, 2] = dt.Rows[i]["CustomerPartNo"].ToString();
                //    GrdItemDetails[i + 1, 3] = dt.Rows[i]["ItemName"].ToString();
                //}
                GrdItemDetails.DataSource = dt;
                SW.SWRowHeaderNocomp(GrdItemDetails);  
            }
            else
            {
                GrdItemDetails.DataSource = dt;
                GrdItemDetails.Refresh();
            }
            SW.ApplicationLog("1/Item Details/FillGrid/16");

        }

        private void FillData(DataTable dt)
        {
            SW.ApplicationLog("1/Item Details/FillData/15");
            //GrdItemDetails.Rows.Count = 1;
            if (dt.Rows.Count > 0)
            {
                //for (int i = 0; i < dt.Rows.Count; i++)
                //{
                //    GrdItemDetails.Rows.Add();
                //    GrdItemDetails[i + 1, 1] = dt.Rows[i]["ItemCode"].ToString();
                //    GrdItemDetails[i + 1, 2] = dt.Rows[i]["CustomerPartNo"].ToString();
                //    GrdItemDetails[i + 1, 3] = dt.Rows[i]["ItemName"].ToString();
                //}
                GrdItemDetails.DataSource = dt;
                SW.SWRowHeaderNocomp(GrdItemDetails);
            }
            SW.ApplicationLog("1/Item Details/FillData/16");
        }

        private void CalculateTotalPages(int PageSize)
        {
            SW.ApplicationLog("1/Item Details/CalculateTotalPages/15");
            dt = BL.SelectItemDetails("", "TotalPage", "", "", "", "", "");
            int rowCount = Convert.ToInt32(dt.Rows[0]["ItemCode"]);
            this.TotalPage = rowCount / PageSize;
            if (rowCount % PageSize > 0) // if remainder is more than  zero 
            {
                this.TotalPage += 1;
            }
            SW.ApplicationLog("1/Item Details/CalculateTotalPages/16");
        }

        private void TbCtrlSupplier_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (TbCtrlSupplier.SelectedTab.Text == "Add")
            {
                if (StrAction != "Update")
                {
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    if (MdlAuto.StrAdd == "0")
                    {
                        BtnSubmit.Enabled = false;
                    }
                    else
                    {
                        BtnSubmit.Enabled = true;
                    }


                    //TxtBrandName.Text = "Vidiem";
                    FillLocation();
                    GrpRev.Visible = false;
                    FillGrid();
                    if (CboMatType.Text != "")
                    {
                        TxtDensity.Text = "7.85";
                    }
                    else
                    {
                        TxtDensity.Text = "0.00";
                    }
                }
            }
            if (TbCtrlSupplier.SelectedTab.Text == "Edit")
            {
                if (Convert.ToDouble(GrdItemDetails.Rows.Count) > 0)
                {
                    TxtPageNo.Text = "1";
                    FillGrid();
                    TxtPageNo.ReadOnly = false;
                    CmbPageSize.SelectedIndex = 0;
                    this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                    //TxtPageNo.Text = "1";
                    
                }
                else
                {
                    TxtPageNo.Text = "1";
                    FillGrid();
                    TxtPageNo.ReadOnly = true;
                    
                    BtnFirst.Visible = false;
                    BtnLast.Visible = false;
                    BtnPrevious.Visible = false;
                    BtnNext.Visible = false;

                }

            }
            else
            {
                if (StrAction == "Cancel")
                {
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    if (MdlAuto.StrAdd == "0")
                    {
                        BtnSubmit.Enabled = false;
                    }
                    else
                    {
                        BtnSubmit.Enabled = true;
                    }


                    FillGrid();
                    if (CboMatType.Text != "")
                    {
                        TxtDensity.Text = "7.85";
                    }
                    else
                    {
                        TxtDensity.Text = "0.00";
                    }
                }
            }
            // Cmbbobox();
        }

        private void GridSupplier_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNocomp(GrdItemDetails);
        }

        private void GridSupplier_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNocomp(GrdItemDetails);
        }

        private void FrmVendor_Activated(object sender, EventArgs e)
        {

            String Temp = "";
            // Temp = SW.SWGetTblFldExa("Parent", "UserMenuDetailsPurchase", "Parent", "Vendor", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
            if (Temp == "")
            {
                MdlAuto.StrUpate = "1";
            }
            else
            {
                MdlAuto.StrUpate = "1";
            }
            String Temp1 = "";
            // Temp1 = SW.SWGetTblFldExa("Parent", "UserMenuDetailsPurchase", "Parent", "Vendor", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
            if (Temp1 == "")
            {
                MdlAuto.StrDelete = "1";
            }
            else
            {
                MdlAuto.StrDelete = "1";
            }

            MdlAuto.StrDelete = "1";
            MdlAuto.StrUpate = "1";
        }



        private void TxtCategory_DoubleClick(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("Category");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemDetails");
                FrmV.ShowDialog(this);
            }
        }

        private void TxtCategory_Enter(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                lblhelp.Visible = true;
            }
        }

        private void TxtCategory_Leave(object sender, EventArgs e)
        {
            lblhelp.Visible = false;
        }

        private void TxtCategory_KeyDown(object sender, KeyEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Category");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemDetails");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
            }
            e.Handled = true;
        }

        private void TxtCategory_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Category");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemDetails");
                    FrmV.ShowDialog(this);
                }
            }
            e.Handled = true;
        }

        private void TxtGroup_DoubleClick(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("Group");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemDetails");
                FrmV.ShowDialog(this);
            }
        }


        private void TxtGroup_Enter(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                lblHp2.Visible = true;
            }
        }

        private void TxtGroup_Leave(object sender, EventArgs e)
        {
            lblHp2.Visible = false;
        }

        private void TxtGroup_KeyDown(object sender, KeyEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Group");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemDetails");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
            }
            e.Handled = true;
        }

        private void TxtGroup_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Group");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemDetails");
                    FrmV.ShowDialog(this);
                }
            }
            e.Handled = true;
        }

        private void TxtUom_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("UOM");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemDetails");
            FrmV.ShowDialog(this);
        }

        private void TxtUom_Enter(object sender, EventArgs e)
        {
            LblHp3.Visible = true;
        }

        private void TxtUom_Leave(object sender, EventArgs e)
        {

            LblHp3.Visible = false;
        }

        private void TxtUom_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("UOM");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemDetails");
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



        private void TxtUom_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("UOM");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemDetails");
                FrmV.ShowDialog(this);
            }
            e.Handled = true;
        }



        private void TxtCost_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.AllowNumeric(TxtCost, e);
        }

        private void TxtMinQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.AllowNumeric(TxtMinQty, e);
        }

        private void TxtMaxQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.AllowNumeric(TxtMaxQty, e);
        }

        private void TxtGroup_TextChanged(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit" || TxtSubGrpCode.Text != "")
            {
                AutoItemCode();
            }
        }

        private void chkRev_CheckedChanged(object sender, EventArgs e)
        {
            SW.ApplicationLog("1/Item Details/chkRev_CheckedChanged/15");
            if (BtnSubmit.Text == "&Update")
            {
                if (SW.ChkReverseData("This Item Code", "Tbl_BOMHd", "PartCode", TxtItemcode.Text, "", "", "BOM") == false)
                {
                    if (SW.ChkReverseData("This Item Code", "Tbl_PrdEntJob", "PartNo", TxtItemcode.Text, "", "", "Production Entry") == false)
                    {

                        String Albhapet2;
                        String Albhapet1;

                        txtRevNo.Text = "";
                        txtRevDate.Text = "";


                        string alpha = "ABCDEFGHIJKLMNOPQRSTUVWXYZ";
                        if (chkRev.Checked == true)
                        {
                            if (chkRev.Checked == true)
                            {

                                MainCode1 = SW.SWGetTblFld("MainCode", "Tbl_ItemHd", "ItemCode", TxtItemcode.Text, "", "", "", "");
                                RevisionNo = SW.SWGetMaxCode("Tbl_ItemHd", "RevNo", "", "MainCode", MainCode1, "");
                                txtRevNo.Text = RevisionNo.ToString();
                                txtRevDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");

                                Alphachk2 = SW.SWGetMaxCode("Tbl_ItemHd", "Alpha2", "", "ItemCode", Item, "");
                                LblReason.Visible = true;
                                TxtReason.Visible = true;
                                TxtCustRev.Clear();
                                TxtCustRev.ReadOnly = false;
                            }
                        }
                        else
                        {
                            Alphachk2 = SW.SWGetMaxCode("Tbl_ItemHd", "Alpha2", "", "ItemCode", Item, "");
                            Alphachk2--;
                            LblReason.Visible = false;
                            TxtReason.Visible = false;

                            MainCode1 = SW.SWGetTblFld("MainCode", "Tbl_ItemHd", "ItemCode", TxtItemcode.Text, "", "", "", "");
                        }
                        if (Alphachk2 < 26)
                        {
                            Albhapet2 = Convert.ToString(alpha[Alphachk2]);
                            Albhapet1 = Convert.ToString(alpha[Alphachk1]);
                           // TxtItemcode.Text = Item.Remove(Item.Length - 3) + "-" + Albhapet1.ToString() + Albhapet2.ToString();
                        }
                        else
                        {
                            Alphachk1 = Alphachk1 + 1;
                            Alphachk2 = 0;
                            Albhapet2 = Convert.ToString(alpha[Alphachk2]);
                            Albhapet1 = Convert.ToString(alpha[Alphachk1]);
                         //   TxtItemcode.Text = Item.Remove(Item.Length - 3) + "-" + Albhapet1.ToString() + Albhapet2.ToString();
                        }
                        SW.SwotConnection().Close();
                    }
                    else
                    {
                        if (SW.ChkReverseData("This Item Code", "Tbl_PrdEntJob", "PartNo", TxtItemcode.Text, "", "", "Production Entry") == true)
                        {

                            String Albhapet2;
                            String Albhapet1;

                            txtRevNo.Text = "";
                            txtRevDate.Text = "";


                            string alpha = "ABCDEFGHIJKLMNOPQRSTUVWXYZ";
                            if (chkRev.Checked == true)
                            {
                                if (chkRev.Checked == true)
                                {

                                    MainCode1 = SW.SWGetTblFld("MainCode", "Tbl_ItemHd", "ItemCode", TxtItemcode.Text, "", "", "", "");
                                    RevisionNo = SW.SWGetMaxCode("Tbl_ItemHd", "RevNo", "", "MainCode", MainCode1, "");
                                    txtRevNo.Text = RevisionNo.ToString();
                                    txtRevDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");

                                    Alphachk2 = SW.SWGetMaxCode("Tbl_ItemHd", "Alpha2", "", "ItemCode", Item, "");
                                    LblReason.Visible = true;
                                    TxtReason.Visible = true;
                                    TxtCustRev.Clear();
                                }
                            }
                            else
                            {
                                Alphachk2 = SW.SWGetMaxCode("Tbl_ItemHd", "Alpha2", "", "ItemCode", Item, "");
                                Alphachk2--;
                                LblReason.Visible = false;
                                TxtReason.Visible = false;

                                MainCode1 = SW.SWGetTblFld("MainCode", "Tbl_ItemHd", "ItemCode", TxtItemcode.Text, "", "", "", "");
                            }
                            if (Alphachk2 < 26)
                            {
                                Albhapet2 = Convert.ToString(alpha[Alphachk2]);
                                Albhapet1 = Convert.ToString(alpha[Alphachk1]);
                               // TxtItemcode.Text = Item.Remove(Item.Length - 3) + "-" + Albhapet1.ToString() + Albhapet2.ToString();
                            }
                            else
                            {
                                Alphachk1 = Alphachk1 + 1;
                                Alphachk2 = 0;
                                Albhapet2 = Convert.ToString(alpha[Alphachk2]);
                                Albhapet1 = Convert.ToString(alpha[Alphachk1]);
                               // TxtItemcode.Text = Item.Remove(Item.Length - 3) + "-" + Albhapet1.ToString() + Albhapet2.ToString();
                            }
                            SW.SwotConnection().Close();
                        }
                    }
                }
                else
                {
                    if (SW.ChkReverseData("This Item Code", "Tbl_BOMHd", "PartCode", TxtItemcode.Text, "", "", "BOM") == true)
                    {
                        if (SW.ChkReverseData("This Item Code", "Tbl_PrdEntJob", "PartNo", TxtItemcode.Text, "", "", "Production Entry") == true)
                        {

                            String Albhapet2;
                            String Albhapet1;

                            txtRevNo.Text = "";
                            txtRevDate.Text = "";


                            string alpha = "ABCDEFGHIJKLMNOPQRSTUVWXYZ";
                            if (chkRev.Checked == true)
                            {
                                if (chkRev.Checked == true)
                                {

                                    MainCode1 = SW.SWGetTblFld("MainCode", "Tbl_ItemHd", "ItemCode", TxtItemcode.Text, "", "", "", "");
                                    RevisionNo = SW.SWGetMaxCode("Tbl_ItemHd", "RevNo", "", "MainCode", MainCode1, "");
                                    txtRevNo.Text = RevisionNo.ToString();
                                    txtRevDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");

                                    Alphachk2 = SW.SWGetMaxCode("Tbl_ItemHd", "Alpha2", "", "ItemCode", Item, "");
                                    LblReason.Visible = true;
                                    TxtReason.Visible = true;
                                    TxtCustRev.Clear();
                                }
                            }
                            else
                            {
                                Alphachk2 = SW.SWGetMaxCode("Tbl_ItemHd", "Alpha2", "", "ItemCode", Item, "");
                                Alphachk2--;
                                LblReason.Visible = false;
                                TxtReason.Visible = false;

                                MainCode1 = SW.SWGetTblFld("MainCode", "Tbl_ItemHd", "ItemCode", TxtItemcode.Text, "", "", "", "");
                            }
                            if (Alphachk2 < 26)
                            {
                                Albhapet2 = Convert.ToString(alpha[Alphachk2]);
                                Albhapet1 = Convert.ToString(alpha[Alphachk1]);
                               // TxtItemcode.Text = Item.Remove(Item.Length - 3) + "-" + Albhapet1.ToString() + Albhapet2.ToString();
                            }
                            else
                            {
                                Alphachk1 = Alphachk1 + 1;
                                Alphachk2 = 0;
                                Albhapet2 = Convert.ToString(alpha[Alphachk2]);
                                Albhapet1 = Convert.ToString(alpha[Alphachk1]);
                              //  TxtItemcode.Text = Item.Remove(Item.Length - 3) + "-" + Albhapet1.ToString() + Albhapet2.ToString();
                            }
                            SW.SwotConnection().Close();
                        }
                        else
                        {
                            if (SW.ChkReverseData("This Item Code", "Tbl_PrdEntJob", "PartNo", TxtItemcode.Text, "", "", "Production Entry") == false)
                            {

                                String Albhapet2;
                                String Albhapet1;

                                txtRevNo.Text = "";
                                txtRevDate.Text = "";


                                string alpha = "ABCDEFGHIJKLMNOPQRSTUVWXYZ";
                                if (chkRev.Checked == true)
                                {
                                    if (chkRev.Checked == true)
                                    {

                                        MainCode1 = SW.SWGetTblFld("MainCode", "Tbl_ItemHd", "ItemCode", TxtItemcode.Text, "", "", "", "");
                                        RevisionNo = SW.SWGetMaxCode("Tbl_ItemHd", "RevNo", "", "MainCode", MainCode1, "");
                                        txtRevNo.Text = RevisionNo.ToString();
                                        txtRevDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");

                                        Alphachk2 = SW.SWGetMaxCode("Tbl_ItemHd", "Alpha2", "", "ItemCode", Item, "");
                                        LblReason.Visible = true;
                                        TxtReason.Visible = true;
                                        TxtCustRev.Clear();
                                    }
                                }
                                else
                                {
                                    Alphachk2 = SW.SWGetMaxCode("Tbl_ItemHd", "Alpha2", "", "ItemCode", Item, "");
                                    Alphachk2--;
                                    LblReason.Visible = false;
                                    TxtReason.Visible = false;

                                    MainCode1 = SW.SWGetTblFld("MainCode", "Tbl_ItemHd", "ItemCode", TxtItemcode.Text, "", "", "", "");
                                }
                                if (Alphachk2 < 26)
                                {
                                    Albhapet2 = Convert.ToString(alpha[Alphachk2]);
                                    Albhapet1 = Convert.ToString(alpha[Alphachk1]);
                                  //  TxtItemcode.Text = Item.Remove(Item.Length - 3) + "-" + Albhapet1.ToString() + Albhapet2.ToString();
                                }
                                else
                                {
                                    Alphachk1 = Alphachk1 + 1;
                                    Alphachk2 = 0;
                                    Albhapet2 = Convert.ToString(alpha[Alphachk2]);
                                    Albhapet1 = Convert.ToString(alpha[Alphachk1]);
                                 //   TxtItemcode.Text = Item.Remove(Item.Length - 3) + "-" + Albhapet1.ToString() + Albhapet2.ToString();
                                }
                                SW.SwotConnection().Close();
                            }
                        }
                    }
                }
            }
            SW.ApplicationLog("1/Item Details/chkRev_CheckedChanged/16");
        }

        private void TxtReorder_KeyPress(object sender, KeyPressEventArgs e)
        {

            SW.AllowNumeric(TxtReorder, e);
        }

        private void TxtMinOreder_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.AllowNumeric(TxtMinOreder, e);
        }

        private void TxtWatts_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.AllowNumeric(TxtWatts, e);
        }

        private void TxtVoltage_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.AllowNumeric(TxtVoltage, e);
        }

        private void ChkSelectAll1_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkSelectAll1.Checked == true)
            {
                for (int i = 0; i < GrdLocation1.Rows.Count - 1; i++)
                {
                    GrdLocation1[i + 1, 3] = true;
                }
            }
            else if (ChkSelectAll1.Checked == false)
            {
                for (int i = 0; i < GrdLocation1.Rows.Count - 1; i++)
                {
                    GrdLocation1[i + 1, 3] = false;
                }
            }
        }

        private void TxtHeight_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.AllowNumeric(TxtHeight, e);
        }

        private void TxtWeight_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.AllowNumeric(TxtWeight, e);
        }

        private void TxtThick_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.AllowNumeric(TxtThick, e);
        }

        private void TxtClass_DoubleClick(object sender, EventArgs e)
        {

            Callsearch("Class");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemDetails");
            FrmV.ShowDialog(this);
        }

        private void TxtClass_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Class");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemDetails");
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

        private void TxtClass_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Class");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemDetails");
                FrmV.ShowDialog(this);
            }
            e.Handled = true;
        }

        private void TxtClass_Enter(object sender, EventArgs e)
        {
            LblHelpSpec.Visible = true;
        }

        private void TxtClass_Leave(object sender, EventArgs e)
        {
            LblHelpSpec.Visible = false;
        }

        private void ChkBulkIssue_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkBulkIssue.Checked == true)
            {
                LblMaxIss.Visible = true;
                LblMinIss.Visible = true;
                TxtMinIssue.Visible = true;
                TxtMinUom.Visible = true;
                TxtMaxIssue.Visible = true;
                TxtMaxUom.Visible = true;

            }
            else
            {
                LblMaxIss.Visible = false;
                LblMinIss.Visible = false;
                TxtMinIssue.Visible = false;
                TxtMinUom.Visible = false;
                TxtMaxIssue.Visible = false;
                TxtMaxUom.Visible = false;
            }
        }

        private void TxtMinUom_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("UOMMin");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemDetails");
            FrmV.ShowDialog(this);
        }

        private void TxtMinUom_KeyDown(object sender, KeyEventArgs e)
        {

            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("UOMMin");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemDetails");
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

        private void TxtMinUom_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("UOMMin");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemDetails");
                FrmV.ShowDialog(this);
            }
            e.Handled = true;
        }

        private void TxtMaxUom_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("UOMMax");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemDetails");
            FrmV.ShowDialog(this);
        }


        private void TxtMaxUom_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("UOMMax");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemDetails");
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

        private void TxtMaxUom_KeyPress(object sender, KeyPressEventArgs e)
        {

            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("UOMMax");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemDetails");
                FrmV.ShowDialog(this);
            }
            e.Handled = true;
        }

        private void TxtMinUom_Enter(object sender, EventArgs e)
        {
            SW.VisibleF1Hlp(TxtMinUom, LblUomHelp, 2);
        }

        private void TxtMinUom_Leave(object sender, EventArgs e)
        {
            LblUomHelp.Visible = false;
        }

        private void TxtMaxUom_Leave(object sender, EventArgs e)
        {
            LblUomHelp.Visible = false;
        }

        private void TxtMaxUom_Enter(object sender, EventArgs e)
        {
            SW.VisibleF1Hlp(TxtMaxUom, LblUomHelp, 2);
        }

        private void TxtMinIssue_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.AllowNumeric(TxtMinIssue, e);
        }

        private void TxtMaxIssue_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.AllowNumeric(TxtMaxIssue, e);
        }

        private void TxtMaingroup_TextChanged(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit" || TxtSubGrpCode.Text != "")
            {
                AutoItemCode();
            }
        }

        private void txtConversionUom_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("CUOM");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemDetails");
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

        private void txtConversionUom_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("CUOM");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemDetails");
                FrmV.ShowDialog(this);
            }
            e.Handled = true;
        }

        private void txtConversionUom_Enter(object sender, EventArgs e)
        {
            label3.Visible = true;
        }

        private void txtConversionUom_Leave(object sender, EventArgs e)
        {
            label3.Visible = false;
        }

        private void txtConversionUom_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("CUOM");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemDetails");
            FrmV.ShowDialog(this);
        }


        private void chkConvUom_CheckedChanged(object sender, EventArgs e)
        {
            if (chkConvUom.Checked == true)
            {
                txtConversionUom.Visible = true;
                LBL29.Visible = true;
                label3.Visible = true;
            }
            else
            {
                txtConversionUom.Visible = false;
                LBL29.Visible = false;
                label3.Visible = false;
            }
        }

        private void cmbItemCategory_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void GrdflxEqualItem_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (GrdflxEqualItem.ColSel == 2)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("EqualItem");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemDetails");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
        }

        private void GrdflxEqualItem_KeyDown(object sender, KeyEventArgs e)
        {
            if (GrdflxEqualItem.ColSel == 1)
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("EqualItem");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemDetails");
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
            if (Convert.ToString(GrdflxEqualItem[GrdflxEqualItem.Row, GrdflxEqualItem.ColSel]) != "")
            {
                if (e.KeyCode == Keys.F2)
                {
                    SW.C1RowDelete(GrdflxEqualItem);
                    SW.SWRowHeaderNocomp(GrdflxEqualItem);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(GrdflxEqualItem);
                SW.SWRowHeaderNocomp(GrdflxEqualItem);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(GrdflxEqualItem, GrdflxEqualItem.Cols.Count, 13);
            }

        }

        private void GrdflxEqualItem_Enter(object sender, EventArgs e)
        {
            if (GrdflxEqualItem.ColSel == 1)
            {
                lblhelp1.Visible = true;
            }
            else
            {
                lblhelp1.Visible = false;
            }
            if (GrdflxEqualItem.Rows.Count > 1)
            {
                LblRowDel.Visible = true;
            }
            lblRowIns.Visible = true;
        }

        private void GrdflxEqualItem_Leave(object sender, EventArgs e)
        {
            if (GrdflxEqualItem.ColSel == 1)
            {
                lblhelp1.Visible = true;
            }
            else
            {
                lblhelp1.Visible = false;
            }
            lblRowIns.Visible = false;
            if (GrdflxEqualItem.Rows.Count > 1)
            {
                LblRowDel.Visible = true;
            }
            else
            {
                LblRowDel.Visible = false;
            }
        }

        private void BtnPrevious_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = 1;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid();
        }

        private void BtnFirst_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex > 1)
            {
                this.CurrentPageIndex--;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid();
            }
        }

        private void BtnNext_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex < this.TotalPage)
            {
                this.CurrentPageIndex++;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid();

            }
        }

        private void BtnLast_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = TotalPage;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid();
        }

        private void TxtPageNo_TextChanged(object sender, EventArgs e)
        {
            if (GrdItemDetails.Rows.Count > 1)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);

                    if (Convert.ToInt32(TxtPageNo.Text) > TotalPage && TotalPage > 0)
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
                TxtPageNo.Text = "1";
            }
        }

        private void TxtPageNo_Validated(object sender, EventArgs e)
        {
            if (GrdItemDetails.Rows.Count > 1)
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




        private void GrdItemDetails_Click(object sender, EventArgs e)
        {
            if (GrdItemDetails.MouseRow > 0)
            {
                int selectedRow = GrdItemDetails.Row;
                if (Convert.ToString(GrdItemDetails[selectedRow, 1]) != "")
                {
                    //if (MdlAuto.StrUserName.ToUpper() == "SWOT" || MdlAuto.StrUserName.ToUpper() == "RND")
                    //{
                    if (GrdItemDetails.ColSel == 4)
                    {
                        SW.ApplicationLog("1/Item Details/Update/15");
                        SW.SetFunctionalrights("Purchase", "Item Master");

                        StrAction = "Update";

                        BtnSubmit.Text = "&Update";
                        TxtItemName.Text = Convert.ToString(GrdItemDetails[selectedRow, 1]);
                        Item = Convert.ToString(GrdItemDetails[selectedRow, 1]);
                        DisplayHeaderTable(Convert.ToString(GrdItemDetails[selectedRow, 1]), "SelectHd");
                        displaydttable(Convert.ToString(GrdItemDetails[selectedRow, 1]), "LocationName");
                        displayEqulaItem(Convert.ToString(GrdItemDetails[selectedRow, 1]), "EqualItem");
                        displayWorkCenter(Convert.ToString(GrdItemDetails[selectedRow, 1]), "WorkCenter");
                        DisplayDtTable1(Convert.ToString(GrdItemDetails[selectedRow, 1]), "Update");
                        DisplayHeaderTable1(Convert.ToString(GrdItemDetails[selectedRow, 1]), "DrawRevNo");
                        TbCtrlSupplier.SelectedTab = Add;
                        TxtSubGroup.Focus();
                        chkRev.Visible = true;
                        LblReason.Visible = true;
                        TxtReason.Visible = true;
                        GrpRev.Visible = true;
                        SW.SWFormButtonStatus(this, "Update");
                        if (MdlAuto.StrUpate == "0")
                        {
                            BtnSubmit.Enabled = false;
                        }
                        else
                        {
                            BtnSubmit.Enabled = true;
                        }


                        GrdItemDetails.Col = 1;
                        SW.ApplicationLog("1/Item Details/Update/16");
                        ChkRevNo.Visible = true;
                        ChkRevNo.Checked = false;
                        TxtDrwRevNo.ReadOnly = true;
                    }
                    else if (GrdItemDetails.ColSel == 5)
                    {
                        SW.ApplicationLog("1/Item Details/Delete/15");
                        SW.SetFunctionalrights("Purchase", "Item Master");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }

                        if (SW.ChkReverseData("This Item Code", "Tbl_ItemApproval", "ItemCode", Convert.ToString(GrdItemDetails[selectedRow, 1]), "", "", "Item Approval"))
                        {

                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                TxtItemName.Text = Convert.ToString(GrdItemDetails[selectedRow, 1]);
                                Item = Convert.ToString(GrdItemDetails[selectedRow, 1]);
                                DisplayHeaderTable(Convert.ToString(GrdItemDetails[selectedRow, 1]), "SelectHd");
                                displaydttable(Convert.ToString(GrdItemDetails[selectedRow, 1]), "LocationName");
                                displayEqulaItem(Convert.ToString(GrdItemDetails[selectedRow, 1]), "EqualItem");
                                if (Convert.ToString(TxtDrawingNoPath.Text) != "")
                                {
                                    if (txtRevNo.Text == "")
                                    {
                                        txtRevNo.Text = "0";
                                    }

                                    string sp1 = Convert.ToString(TxtDrawingNoPath.Text);
                                    string[] sps1;
                                    sps1 = sp1.Split(".".ToCharArray());
                                    string fileName = (TxtItemcode.Text + txtRevNo.Text);
                                    //+ FileExtension;
                                    string ExsitFile = System.IO.Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().Location) + "\\ItemDrawingNo\\" + fileName + "." + sps1.Last();
                                    try
                                    {
                                        System.IO.File.Delete(ExsitFile);
                                    }
                                    catch (System.IO.IOException e1)
                                    {
                                        Console.WriteLine(e1.Message);
                                        return;
                                    }
                                }

                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.SelectItemDetails(Convert.ToString(GrdItemDetails[selectedRow, 1]), "Delete", "", "", MdlAuto.StrUserName, "", "");
                                GrdItemDetails.Col = 1;
                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                if (StrDeleteErrorResult == "547")
                                {
                                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                }
                                else if (StrDeleteErrorResult == "No Error")
                                {
                                    MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                                }
                                else
                                {
                                    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                }

                                CmbPageSize.SelectedIndex = 0;
                                this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                                Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                                FillGrid();
                                TxtPageNo.Text = "1";
                                SW.SWCntrlsClear(this);
                                SW.SWFormButtonStatus(this, "Save");
                                if (MdlAuto.StrAdd == "0")
                                {
                                    BtnSubmit.Enabled = false;
                                }
                                else
                                {
                                    BtnSubmit.Enabled = true;
                                }
                                BtnSubmit.Text = "&Submit";
                                StrAction = "Save";
                                AutoComplete();
                                if (GrdItemDetails.Rows.Count > 1)
                                {
                                    TxtPageNo.Text = "1";
                                    TxtPageNo.ReadOnly = false;
                                }
                                else
                                {
                                    TxtPageNo.Text = "1";
                                    TxtPageNo.ReadOnly = true;

                                }
                                CmbClassification.SelectedIndex = 0; cmbItemCategory.SelectedIndex = 0; CmbItemType.SelectedIndex = 0; CmbImport.SelectedIndex = 0; CmbMould.SelectedIndex = 0;
                                CobExDuty.SelectedIndex = 0; CobTax.SelectedIndex = 0; cmbserial.SelectedIndex = 2;
                                CmbBom.SelectedIndex = 0;
                            }
                            GrdItemDetails.Col = 1;
                        }
                        SW.ApplicationLog("1/Item Details/Delete/16");
                    }

                    //  }
                }
            }
        }

        private void TxtTarNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Tariff");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemDetails");
            FrmV.ShowDialog(this);
        }

        private void TxtTarNo_Enter(object sender, EventArgs e)
        {
            SW.VisibleF1Hlp(TxtTarNo, label27, 0);
        }

        private void TxtTarNo_Leave(object sender, EventArgs e)
        {
            label27.Visible = false;
        }

        private void TxtTarNo_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Tariff");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemDetails");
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

        private void TxtTarNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Tariff");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemDetails");
                FrmV.ShowDialog(this);
            }
            e.Handled = true;
        }

        private void TxtDrawingNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.AllowAlphaNumeric(TxtDrawingNo, e);
        }

        private void TxtProductSeries_KeyPress(object sender, KeyPressEventArgs e)
        {
            //SW.AllowAlphaNumeric(TxtProductSeries, e);
        }

        private void TxtModel_KeyPress(object sender, KeyPressEventArgs e)
        {
            //SW.AllowAlphaNumeric(TxtModel, e);
        }

        private void TxtMinIssue_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(TxtMinIssue);
        }

        private void TxtMaxIssue_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(TxtMaxIssue);
        }


        private void TxtCost_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(TxtCost);
        }

        private void TxtMaxQty_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(TxtMaxQty);
        }

        private void TxtMinQty_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(TxtMinQty);
        }

        private void TxtReorder_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(TxtReorder);
        }

        private void TxtMinOreder_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(TxtMinOreder);
        }

        private void TxtWatts_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(TxtWatts);
        }

        private void TxtHeight_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(TxtHeight);
        }

        private void TxtThick_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(TxtThick);
        }

        private void TxtWeight_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(TxtWeight);
        }

        private void TxtVoltage_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(TxtVoltage);
        }

        private void TxtColour_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SpaceValidate(TxtColour, e);
            SW.charValidate(TxtColour, e);
        }

        private void TxtItemName_KeyPress(object sender, KeyPressEventArgs e)
 {
            //SW.SpaceValidate(TxtItemName, e);
            DataTable dt1 = new DataTable();
            dt1 = BL.SelectItemDetails(Convert.ToString(TxtItemName.Text), "AutoCompleteItamName1", "", "", "", "", "");
            if (dt1.Rows.Count > 0)
            {
                SW.SWSetAutoCompleteTextBox(TxtItemName, dt1);
            }
        }


        private void TxtMinIssue_KeyPress_1(object sender, KeyPressEventArgs e)
        {

        }

        private void TxtMaxIssue_KeyPress_1(object sender, KeyPressEventArgs e)
        {

        }

        private void TxtMinIssue_Validated_1(object sender, EventArgs e)
        {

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
            TxtPageNo_Validated("", e);
            TxtSCategory.Clear();
            TxtSItemName.Clear();
            TxtSCategory.Focus();
        }

        private void GrdLocation1_Click(object sender, EventArgs e)
        {

        }

        private void TxtDrawingNo_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            //SW.AllowAlphaNumeric(TxtDrawingNo, e);
        }

        private void TxtModel_KeyPress_1(object sender, KeyPressEventArgs e)
        {

        }

        private void TxtColour_Validated(object sender, EventArgs e)
        {
            SW.TextValidate(TxtColour, 3, 10, "Color");
        }

        private void GrdflxEqualItem_MouseDoubleClick(object sender, MouseEventArgs e)
        {
            if (GrdflxEqualItem.MouseRow > 0 && GrdflxEqualItem.Col > 0)
            {
                if (GrdflxEqualItem.ColSel == 1)
                {
                    Callsearch("EqualItem");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemDetails");
                    FrmV.ShowDialog(this);
                }
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            SW.ApplicationLog("1/Item Details/TxtSSupplierCode_TextChanged/15");
            //GrdItemDetails.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.SelectItemDetails(TxtSCategory.Text, "Get", TxtfMaingroupCode.Text, TxtfSubgroupCode.Text, TxtFilterCustomerNo.Text, "", "");
            if (dt.Rows.Count > 0)
            {
                //for (int i = 0; i < dt.Rows.Count; i++)
                //{
                //    GrdItemDetails.Rows.Add();
                //    GrdItemDetails[i + 1, 1] = dt.Rows[i]["ItemCode"].ToString();
                //    GrdItemDetails[i + 1, 2] = dt.Rows[i]["CustomerPartNo"].ToString();
                //    GrdItemDetails[i + 1, 3] = dt.Rows[i]["ItemName"].ToString();
                //}
                GrdItemDetails.DataSource = dt;
            }
            SW.SWRowHeaderNocomp(GrdItemDetails);

            SW.ApplicationLog("1/Item Details/TxtSSupplierCode_TextChanged/16");
        }

        private void BtnWeight_Click(object sender, EventArgs e)
        {
            if (TxtDensity.Text != "")
            {
                digit();
                switch (CboMatType.Text)
                {
                    case "Solid Round":
                        //TxtWght.Text = Convert.ToString(Math.Round(((3.14 * ((Math.Pow(Convert.ToDouble(TxtSp7.Text), 2)) / 4) * Convert.ToDouble(TxtSp4.Text)) / 1000000) * Convert.ToDouble(TxtDensity.Text), 3));
                        TxtWght.Text = Convert.ToString(Math.Round(((3.14 * Convert.ToDouble(TxtSp7.Text) * Convert.ToDouble(TxtSp4.Text) * Convert.ToDouble(TxtSp4.Text) * Convert.ToDouble(TxtDensity.Text)) / 4) / 1000000, 5));
                        TxtCalculateWeight1.Text = Convert.ToString(Math.Round(((3.14 * ((Math.Pow(Convert.ToDouble(TxtSp8.Text), 2)) / 4) * Convert.ToDouble(TxtSp5.Text)) / 1000000) * Convert.ToDouble(TxtDensity.Text), 3));
                        TxtCalculateWeight2.Text = Convert.ToString(Math.Round(((3.14 * ((Math.Pow(Convert.ToDouble(TxtSp9.Text), 2)) / 4) * Convert.ToDouble(TxtSp6.Text)) / 1000000) * Convert.ToDouble(TxtDensity.Text), 3));
                        TxtWghtMtr.Text = "0.00";
                        break;

                    case "Perforated Sheet":
                        TxtDensity.Text = "4.58";
                        double weight = (Convert.ToDouble(TxtSp7.Text) * Convert.ToDouble(TxtSp4.Text) * Convert.ToDouble(TxtSp1.Text) * Convert.ToDouble(TxtDensity.Text)) / 1000000;
                        double weight1 = (Convert.ToDouble(TxtSp8.Text) * Convert.ToDouble(TxtSp5.Text) * Convert.ToDouble(TxtSp2.Text) * Convert.ToDouble(TxtDensity.Text)) / 1000000;
                        double weight2 = (Convert.ToDouble(TxtSp9.Text) * Convert.ToDouble(TxtSp6.Text) * Convert.ToDouble(TxtSp3.Text) * Convert.ToDouble(TxtDensity.Text)) / 1000000;
                        TxtWght.Text = Math.Round(weight, 5).ToString();
                        TxtCalculateWeight1.Text = Math.Round(weight1, 3).ToString();
                        TxtCalculateWeight2.Text = Math.Round(weight2, 3).ToString();
                        TxtWghtMtr.Text = "0.00";
                        break;


                    case "Sheet/Plate/Flat":
                        if (TxtDensity.Text == "")
                        {
                            TxtDensity.Text = "7.85";
                        }
                        TxtWght.Text = Convert.ToString(Math.Round(((Convert.ToDouble(TxtSp1.Text) * Convert.ToDouble(TxtSp4.Text) * Convert.ToDouble(TxtSp7.Text)) / 1000000 * Convert.ToDouble(TxtDensity.Text)), 3));
                        break;
                    case "Square Bar":
                    case "Square Tube":
                        if (TxtDensity.Text == "")
                        {
                            TxtDensity.Text = "7.85";
                        }
                        double SQweight1 = 0.00;
                        //SQweight1 = (Convert.ToDouble(TxtSp7.Text) * Convert.ToDouble(TxtSp4.Text) * Convert.ToDouble(TxtSp1.Text) * Convert.ToDouble(TxtDensity.Text)) / 1000000;
                        //TxtWght.Text = Math.Round(SQweight1, 3).ToString();
                        //SQweight1 = (Convert.ToDouble(TxtSp8.Text) * Convert.ToDouble(TxtSp5.Text) * Convert.ToDouble(TxtSp2.Text) * Convert.ToDouble(TxtDensity.Text)) / 1000000;
                        //TxtCalculateWeight1.Text = Math.Round(SQweight1, 3).ToString();
                        //SQweight1 = (Convert.ToDouble(TxtSp9.Text) * Convert.ToDouble(TxtSp6.Text) * Convert.ToDouble(TxtSp3.Text) * Convert.ToDouble(TxtDensity.Text)) / 1000000;
                        //TxtCalculateWeight2.Text = Math.Round(SQweight1, 3).ToString();
                        TxtWght.Text = Convert.ToString(Math.Round(((2 * Convert.ToDouble(TxtSp1.Text) * (Convert.ToDouble(TxtSp4.Text) + Convert.ToDouble(TxtSp4.Text) - (2 * Convert.ToDouble(TxtSp1.Text))) * Convert.ToDouble(TxtSp7.Text) * Convert.ToDouble(TxtDensity.Text)) / 1000000), 3));
                        TxtWghtMtr.Text = "0.00";
                        //    TxtWght.Text = Convert.ToString(Math.Round(((Convert.ToDouble(TxtSp1.Text) * Convert.ToDouble(TxtSp4.Text) * Convert.ToDouble(TxtSp7.Text)) / 1000000 * Convert.ToDouble(TxtDensity.Text)), 3));
                        break;


                    case "Round Tube":
                        TxtWghtMtr.Text = Convert.ToString(Math.Round((Convert.ToDouble(TxtSp4.Text) - Convert.ToDouble(TxtSp1.Text)) * (Convert.ToDouble(TxtSp1.Text) * 0.024653), 3));
                        TxtWght.Text = Convert.ToString(Math.Round((Convert.ToDouble(TxtWghtMtr.Text) * Convert.ToDouble(TxtSp7.Text)) / 1000, 5));

                        TxtCalculateWeight1.Text = Convert.ToString(Math.Round((Convert.ToDouble(Convert.ToString(Math.Round((Convert.ToDouble(TxtSp5.Text) - Convert.ToDouble(TxtSp2.Text)) * (Convert.ToDouble(TxtSp2.Text) * 0.024653), 3))) * Convert.ToDouble(TxtSp8.Text)) / 1000, 3));
                        TxtCalculateWeight2.Text = Convert.ToString(Math.Round((Convert.ToDouble(Convert.ToString(Math.Round((Convert.ToDouble(TxtSp6.Text) - Convert.ToDouble(TxtSp3.Text)) * (Convert.ToDouble(TxtSp3.Text) * 0.024653), 3))) * Convert.ToDouble(TxtSp9.Text)) / 1000, 3));

                        break;
                    case "Rectangular Tube":
                        int L = 0;
                        int B = 0;
                        if (TxtSp4.Text.IndexOf('X') > 0)
                        {
                            L = Convert.ToInt32(TxtSp4.Text.Substring(1, TxtSp4.Text.IndexOf('X') - 1));
                            B = Convert.ToInt32(TxtSp4.Text.Substring(TxtSp4.Text.IndexOf('X') + 1, TxtSp4.Text.Length));
                        }
                        TxtWghtMtr.Text = Convert.ToString(Math.Round(((2 * (L + B) / 3.14) - Convert.ToDouble(TxtSp1.Text)) * Convert.ToDouble(TxtSp1.Text) * 0.024653, 3));
                        TxtWght.Text = Convert.ToString(Math.Round((Convert.ToDouble(TxtWghtMtr.Text) * Convert.ToDouble(TxtSp7.Text)) / 1000, 5));
                        L = 0; B = 0;
                        if (TxtSp5.Text.IndexOf('X') > 0)
                        {
                            L = Convert.ToInt32(TxtSp5.Text.Substring(1, TxtSp5.Text.IndexOf('X') - 1));
                            B = Convert.ToInt32(TxtSp5.Text.Substring(TxtSp5.Text.IndexOf('X') + 1, TxtSp5.Text.Length));
                        }
                        TxtCalculateWeight1.Text = Convert.ToString(Math.Round((Convert.ToDouble(Convert.ToString(Math.Round(((2 * (L + B) / 3.14) - Convert.ToDouble(TxtSp2.Text)) * Convert.ToDouble(TxtSp2.Text) * 0.024653, 3))) * Convert.ToDouble(TxtSp8.Text)) / 1000, 3));
                        L = 0; B = 0;
                        if (TxtSp6.Text.IndexOf('X') > 0)
                        {
                            L = Convert.ToInt32(TxtSp6.Text.Substring(1, TxtSp6.Text.IndexOf('X') - 1));
                            B = Convert.ToInt32(TxtSp6.Text.Substring(TxtSp6.Text.IndexOf('X') + 1, TxtSp6.Text.Length));
                        }
                        TxtCalculateWeight2.Text = Convert.ToString(Math.Round((Convert.ToDouble(Convert.ToString(Math.Round(((2 * (L + B) / 3.14) - Convert.ToDouble(TxtSp3.Text)) * Convert.ToDouble(TxtSp3.Text) * 0.024653, 3))) * Convert.ToDouble(TxtSp9.Text)) / 1000, 3));

                        break;
                    case "Angles":
                        TxtWghtMtr.Text = Convert.ToString(Math.Round(((Convert.ToDouble(TxtSp7.Text) * Convert.ToDouble(TxtSp7.Text) * Convert.ToDouble(TxtSp4.Text)) * Convert.ToDouble(TxtDensity.Text) / 1000000), 3));
                        TxtWght.Text = Convert.ToString(Math.Round((Convert.ToDouble(TxtSp7.Text) * Convert.ToDouble(TxtSp7.Text) * Convert.ToDouble(TxtSp4.Text)) * Convert.ToDouble(TxtDensity.Text) / 1000000, 5));

                        TxtCalculateWeight1.Text = Convert.ToString(Math.Round((Convert.ToDouble(TxtSp8.Text) * Convert.ToDouble(TxtSp8.Text) * Convert.ToDouble(TxtSp5.Text)) * Convert.ToDouble(TxtDensity.Text) / 1000000, 3));
                        TxtCalculateWeight2.Text = Convert.ToString(Math.Round((Convert.ToDouble(TxtSp9.Text) * Convert.ToDouble(TxtSp9.Text) * Convert.ToDouble(TxtSp6.Text)) * Convert.ToDouble(TxtDensity.Text) / 1000000, 3));

                        break;
                    case "Hexagonal Bar":
                          TxtWght.Text = Convert.ToString(Math.Round(((Convert.ToDouble(TxtDensity.Text) * Convert.ToDouble(TxtSp7.Text) * Convert.ToDouble(TxtSp4.Text))),5));
                          TxtCalculateWeight1.Text = Convert.ToString(Math.Round(((Convert.ToDouble(TxtDensity.Text) * Convert.ToDouble(TxtSp7.Text) * Convert.ToDouble(TxtSp4.Text))), 3));
                          TxtCalculateWeight2.Text = Convert.ToString(Math.Round(((Convert.ToDouble(TxtDensity.Text) * Convert.ToDouble(TxtSp7.Text) * Convert.ToDouble(TxtSp4.Text))), 3));
                        //TxtWghtMtr.Text = "0.00";
                        break;
                        
                    //case "Square Tube":
                    //    double qty = 0;

                    //    break;
                    default:
                        if (TxtWghtMtr.Text == "")
                        {
                            TxtWghtMtr.Text = "0.00";
                        }
                        TxtWght.Text = Convert.ToString(Math.Round((Convert.ToDouble(TxtSp7.Text) * Convert.ToDouble(TxtWghtMtr.Text)) / 1000, 5));
                        TxtCalculateWeight1.Text = Convert.ToString(Math.Round((Convert.ToDouble(TxtSp8.Text) * Convert.ToDouble(TxtWghtMtr.Text)) / 1000, 5));
                        TxtCalculateWeight2.Text = Convert.ToString(Math.Round((Convert.ToDouble(TxtSp9.Text) * Convert.ToDouble(TxtWghtMtr.Text)) / 1000, 5));
                        break;



                }

                if (TxtWghtMtr.Text == "")
                {
                    TxtWghtMtr.Text = "0.00";
                }
                if (TxtLandCost.Text == "")
                {
                    TxtLandCost.Text = "0.00";
                }
            }
            else
            {
                MessageBox.Show("Please Select Density", SW.strCompanyName);
            }
        }

        private void TxtSp1_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtSp1.Text, e);
        }

        private void TxtSp2_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtSp2.Text, e);
        }

        private void TxtSp3_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtSp3.Text, e);
        }

        private void TxtSp4_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtSp4.Text, e);
        }

        private void TxtSp5_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtSp5.Text, e);
        }

        private void TxtSp6_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtSp6.Text, e);
        }

        private void TxtSp7_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtSp7.Text, e);
        }

        private void TxtSp8_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtSp8.Text, e);
        }

        private void TxtSp9_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtSp9.Text, e);
        }

        private void TxtMinStk_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtSp1.Text, e);
        }

        private void TxtDensity_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtDensity.Text, e);
        }

        private void TxtWght_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtWght.Text, e);
        }

        private void TxtWghtMtr_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtLandCost_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtLandCost.Text, e);
        }

        private void TxtCustPartNo_Leave(object sender, EventArgs e)
        {
            //try
            //{
            //    if (BtnSubmit.Text == "&Submit")
            //    {
            //        if (TxtCustPartNo.Text != "")
            //        {
            //            if (SW.ChkRepeatData("Tbl_ItemHd", "CustomerPartNo", TxtCustPartNo.Text) == false)
            //            {
            //                TxtCustPartNo.Text = "";
            //                TxtCustPartNo.Focus();
            //            }
            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtCustPartNo_TextChanged(object sender, EventArgs e)
        {
            //try
            //{
            //    if (BtnSubmit.Text == "&Submit")
            //    {
            //        if (TxtCustPartNo.Text != "")
            //        {
            //            if (SW.ChkRepeatData("Tbl_ItemHd", "CustomerPartNo", TxtCustPartNo.Text) == false)
            //            {
            //                TxtCustPartNo.Text = "";
            //                TxtCustPartNo.Focus();
            //            }
            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtCustPartNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                //if (BtnSubmit.Text == "&Update")
                //{
                //    e.Handled = true;
                //}

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustPartNo_Validated(object sender, EventArgs e)
        {
            if (TxtCustPartNo.Text != string.Empty && StrAction == "Save")
            {
                if (SW.ChkRepeatData("Tbl_ItemHd", "CustomerPartNo", TxtCustPartNo.Text) == false)
                {
                    TxtCustPartNo.Text = "";
                    TxtCustPartNo.Focus();
                }
            }
            else if (TxtCustPartNo.Text != string.Empty && BtnSubmit.Text == "&Update" && UpdateCustPart != TxtCustPartNo.Text)
            {
                if (SW.ChkRepeatData("Tbl_ItemHd", "CustomerPartNo", TxtCustPartNo.Text) == false)
                {
                    TxtCustPartNo.Text = "";
                    TxtCustPartNo.Focus();
                }
            }
        }

        private void TxtfSubgroupCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("FilterSubGroup");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemDetails");
            FrmV.ShowDialog(this);
        }

        private void TxtfSubgroupCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("FilterSubGroup");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemDetails");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            }
        }

        private void TxtfSubgroupCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Back)
            {
                Callsearch("FilterSubGroup");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemDetails");
                FrmV.ShowDialog(this);
            }
            else
            {
                TxtfSubgroupCode.Clear();
                TxtfSubgroupName.Clear();
                e.Handled = true;
            }
        }

        private void TxtfMaingroupCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("FilterMainGroup");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemDetails");
            FrmV.ShowDialog(this);
        }

        private void TxtfMaingroupCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("FilterMainGroup");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemDetails");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            }
        }

        private void TxtfMaingroupCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Back)
            {
                Callsearch("FilterMainGroup");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemDetails");
                FrmV.ShowDialog(this);
            }
            else
            {
                TxtfMaingroupCode.Clear();
                TxtfMaingroupName.Clear();
                e.Handled = true;
            }
        }

        private void button2_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdItemDetails.Cols[4].Visible = false;
                GrdItemDetails.Cols[5].Visible = false;
                GrdItemDetails.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
                GrdItemDetails.Cols[4].Visible = true;
                GrdItemDetails.Cols[5].Visible = true;
            }
        }

        private void TxtFilterCustomerNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("FilterCusPart");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemDetails");
            FrmV.ShowDialog(this);
        }

        private void TxtFilterCustomerNo_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("FilterCusPart");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemDetails");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            }
        }

        private void TxtFilterCustomerNo_KeyUp(object sender, KeyEventArgs e)
        {

        }

        private void TxtFilterCustomerNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Back)
            {
                Callsearch("FilterCusPart");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemDetails");
                FrmV.ShowDialog(this);
            }
            else
            {
                TxtFilterCustomerNo.Clear();
                e.Handled = true;
            }
        }

        private void TxtStand_Validated(object sender, EventArgs e)
        {
            LengthValidate();
        }

        private void LengthValidate()
        {
            digit();
            if (CmbStd.Text != "Select" && TxtGrade.Text != string.Empty && Convert.ToDouble(TxtSp7.Text) > 0 && Convert.ToDouble(TxtSp4.Text) > 0 && Convert.ToDouble(TxtSp1.Text) > 0)
            {
                DataTable dt = new DataTable();
                if (StrAction == "Save")
                {
                    dt = BL.SelectItemDetails(CmbStd.Text, "Checkvalidate", TxtGrade.Text, TxtSp7.Text, TxtSp4.Text + "|" + TxtSp1.Text, "", "");
                }
                else
                {
                    dt = BL.SelectItemDetails(CmbStd.Text, "Checkvalidate", TxtGrade.Text, TxtSp7.Text, TxtSp4.Text + "|" + TxtSp1.Text + "|" + TxtItemcode.Text, "", "");
                }
                if (dt.Rows.Count > 0)
                {
                    if (Convert.ToInt16(dt.Rows[0]["Data"].ToString()) > 0)
                    {
                        MessageBox.Show("This Type already exist", SW.strCompanyName);
                        CmbStd.SelectedIndex = 0;
                        TxtGrade.SelectedIndex = -1;
                        TxtSp7.Clear();
                        TxtSp4.Clear();
                        TxtSp1.Clear();
                        digit();
                    }
                }

            }
        }

        private void TxtGrade_Validated(object sender, EventArgs e)
        {
            LengthValidate();
        }

        private void TxtSp7_Validated(object sender, EventArgs e)
        {
            LengthValidate();
        }

        private void TxtSp4_Validated(object sender, EventArgs e)
        {
            LengthValidate();
        }

        private void TxtSp1_Validated(object sender, EventArgs e)
        {
            LengthValidate();
        }

        private void digit()
        {
            if (TxtSp1.Text == "") TxtSp1.Text = "0.00";
            if (TxtSp2.Text == "") TxtSp2.Text = "0.00";
            if (TxtSp3.Text == "") TxtSp3.Text = "0.00";
            if (TxtSp4.Text == "") TxtSp4.Text = "0.00";
            if (TxtSp5.Text == "") TxtSp5.Text = "0.00";
            if (TxtSp6.Text == "") TxtSp6.Text = "0.00";
            if (TxtSp7.Text == "") TxtSp7.Text = "0.00";
            if (TxtCalculateWeight1.Text == "") TxtCalculateWeight1.Text = "0.00";
            if (TxtCalculateWeight2.Text == "") TxtCalculateWeight2.Text = "0.00";
        }

        private void BtnBrowse_Click(object sender, EventArgs e)
        {

         
            TbCtrlSupplier.Visible = false;
            PnlExcaelUpLoad.Visible = true;
            TxtInnerPartCode.ReadOnly = true;
            TxtInnerPartName.ReadOnly = true;
            GrdFeasibilityRev.ReadOnly = false;
            GrdFeasibilityRev.Rows.Clear();
            GrdFeasibilityRev.RowCount = 2;
            TxtInnerPartCode.Text = TxtItemcode.Text;
            TxtInnerPartName.Text = TxtItemName.Text;
            if (TxtDrawingNo.Text != "")
            {
                for (int i = 0; i < GrdFeasibilityRev.Rows.Count; i++)
                {
                    GrdFeasibilityRev.Rows[0].Cells[0].Value = Convert.ToString(TxtDrawingNo.Text);
                }
            }
           // GrdFeasibilityRev.Rows.Add();
            if (DtData5.Rows.Count >= 1)
            {
                FillInnerGridItemUpload(DtData5, "DtData5");  
            }
        }
        private void FillInnerGridItemUpload(DataTable DataTab, string st)
        {
            try
            {
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtData5")
                    {
                        GrdFeasibilityRev.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData5.Rows[inti]["ItemCode"].ToString() == TxtInnerPartCode.Text))
                            {
                                GrdFeasibilityRev.Rows.Add();
                                GrdFeasibilityRev.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["DocNo"].ToString();
                                GrdFeasibilityRev.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["DocName"].ToString();
                                GrdFeasibilityRev.Rows[intr].Cells[4].Value = DataTab.Rows[inti]["DocUpload"].ToString();
                                intr += 1;
                               
                            }
                        }
                        SW.SWRowHeaderNo(GrdFeasibilityRev);
                    }
                   
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void DisplayEnquiryFeasibility()
        {
             
            GrdFeasibilityRev.Rows.Clear();
            dt = BL.SelectItemDetails(TxtItemcode.Text, "Update", "", "", "", "", "");
            int row = dt.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i <= dt.Rows.Count - 1; i++)
                {
                    GrdFeasibilityRev.Rows.Add();
                    TxtInnerPartCode.Text = dt.Rows[i]["ItemCode"].ToString();
                    TxtInnerPartName.Text = dt.Rows[i]["ItemName"].ToString();
                   
                    GrdFeasibilityRev.Rows[i].Cells[0].Value = dt.Rows[i]["DocNo"].ToString();
                    GrdFeasibilityRev.Rows[i].Cells[1].Value = dt.Rows[i]["DocName"].ToString();
                    GrdFeasibilityRev.Rows[i].Cells[4].Value = dt.Rows[i]["DocUpload"].ToString();
                }
            }
            SW.SWRowHeaderNo(GrdFeasibilityRev);
      
        }


        private void BtnPreview_Click(object sender, EventArgs e)
        {

            if (TxtDrawingNoPath.Text != "")
            {
                //if (BtnSubmit.Text == "&Update")
                //{
                try
                {
                    System.Diagnostics.Process.Start(Convert.ToString(TxtDrawingNoPath.Text));
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message.ToString());
                }
                // }

            }

        }
        private void FileCopy1()
        {
            try
            {

                string sp = TxtDrawingNoPath.Text;
                string[] sps;
                if (txtRevNo.Text == "")
                {
                    txtRevNo.Text = "0";
                }
                sps = sp.Split(".".ToCharArray());
                string fileName = TxtItemcode.Text + txtRevNo.Text.Replace("/", "-");
                string sourcePath = TxtDrawingNoPath.Text;
                string targetPath = System.IO.Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().Location) + "\\ItemDrawingNo";

                string sourceFile = System.IO.Path.Combine(sourcePath);
                UplodeFile = System.IO.Path.Combine(sourcePath);
                string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                if (!System.IO.Directory.Exists(targetPath))
                {
                    System.IO.Directory.CreateDirectory(targetPath);
                }
                UplodeFile = destFile;
                string ExsitFile = System.IO.Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().Location) + "\\ItemDrawingNo\\" + fileName + "." + sps.Last();
                string File = Path.GetFileName(ExsitFile);

                if (File == fileName + "." + sps.Last())
                {
                    try
                    {
                        System.IO.File.Delete(ExsitFile);
                    }
                    catch (IOException iox)
                    {
                        Console.WriteLine(iox.Message);
                    }
                }
                System.IO.File.Copy(sourceFile, destFile, true);
            }
            catch (System.IO.IOException e)
            {
                Console.WriteLine(e.Message);
                return;
            }
        }

        private void textBox2_TextChanged(object sender, EventArgs e)
        {

        }

        private void txtpurchaseUom_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("UOM1");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemDetails");
            FrmV.ShowDialog(this);
        }

        private void txtpurchaseUom_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("UOM1");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemDetails");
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

        private void txtpurchaseUom_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("UOM1");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemDetails");
                FrmV.ShowDialog(this);
            }
            e.Handled = true;
        }

        private void txtpurchaseUom_Enter(object sender, EventArgs e)
        {
            label56.Visible = true;
        }

        private void txtpurchaseUom_Leave(object sender, EventArgs e)
        {
            label56.Visible = false;
        }

        private void TxtUom_Validated(object sender, EventArgs e)
        {
            //if (txtpurchaseUom.Text != "" && TxtUom.Text!="")
            //{
            //    if (txtpurchaseUom.Text == TxtUom.Text)
            //    {
            //        MessageBox.Show("UOM and Purchase UOM Should not be Same");
            //        TxtUom.Clear();
            //        return;
            //    }
            //}
        }

        private void txtpurchaseUom_Validated(object sender, EventArgs e)
        {
            //if (txtpurchaseUom.Text != "" && TxtUom.Text != "")
            //{
            //    if (txtpurchaseUom.Text == TxtUom.Text)
            //    {
            //        MessageBox.Show("UOM and Purchase UOM Should not be Same");
            //        txtpurchaseUom.Clear();
            //        return;
            //    }
            //}
        }

        private void CboMatType_SelectedIndexChanged(object sender, EventArgs e)
        {
            TxtCalculateWeight1.Text = "0.00";
            TxtCalculateWeight2.Text = "0.00";
            TxtWght.Enabled = false;
            BtnWeight.Visible = true;
            groupBox4.Visible = true;
            TxtWght.Text = "0.00";
            TxtCalculateWeight1.Enabled = false;
            TxtCalculateWeight2.Enabled = false;
            string StrFolderPath = "";
            TxtDensity.Text = "7.85";
            switch (CboMatType.Text)
            {
                case "Solid Round":
                    label30.Text = "Thickness";
                    label31.Text = "Dia";
                    label32.Text = "Length";
                    label45.Visible = false;
                    label30.Visible = false;
                    label44.Visible = false;
                    label43.Visible = false;
                    TxtSp3.Visible = false;
                    TxtSp2.Visible = false;
                    TxtSp1.Visible = false;
                    StrFolderPath = Path.GetDirectoryName(Application.ExecutablePath) + "\\Images\\SolidRound.jpg";
                    pictureBox1.ImageLocation = StrFolderPath;
                    break;
                case "Hexagonal Bar":
                    label30.Text = "Dia";
                    label31.Text = "Dia";
                    label32.Text = "Dia";
                    label45.Visible = false;
                    label30.Visible = false;
                    label44.Visible = false;
                    label43.Visible = false;
                    TxtSp3.Visible = false;
                    TxtSp2.Visible = false;
                    TxtSp1.Visible = false;
                    TxtDensity.Text = "0.0000068";
                    StrFolderPath = Path.GetDirectoryName(Application.ExecutablePath) + "\\Images\\SolidRound.jpg";
                    pictureBox1.ImageLocation = StrFolderPath;
                    break;
                case "Sheet/Plate/Flat":
                     label30.Text = "Thickness";
                    label31.Text = "Width";
                    label32.Text = "Length";

                    label45.Visible = true;
                    label30.Visible = true;
                    label44.Visible = true;
                    label43.Visible = true;
                    TxtSp3.Visible = true;
                    TxtSp2.Visible = true;
                    TxtSp1.Visible = true;
                      StrFolderPath = Path.GetDirectoryName(Application.ExecutablePath) + "\\Images\\Sheet.jpg";
                    pictureBox1.ImageLocation = StrFolderPath;

                    break;
                case "Perforated Sheet":
                    label30.Text = "Thickness";
                    label31.Text = "Width";
                    label32.Text = "Length";

                    label45.Visible = true;
                    label30.Visible = true;
                    label44.Visible = true;
                    label43.Visible = true;
                    TxtSp3.Visible = true;
                    TxtSp2.Visible = true;
                    TxtSp1.Visible = true;

                    break;
                case "Round Tube":
                    label30.Text = "Thickness";
                    label31.Text = "OD";
                    label32.Text = "Length";
                    label45.Visible = true;
                    label30.Visible = true;
                    label44.Visible = true;
                    label43.Visible = true;
                    TxtSp3.Visible = true;
                    TxtSp2.Visible = true;
                    TxtSp1.Visible = true;
                     StrFolderPath = Path.GetDirectoryName(Application.ExecutablePath) + "\\Images\\RoundTube.jpg";
                    pictureBox1.ImageLocation = StrFolderPath;
                    break;
                case "Rectangular Tube":
                       label30.Text = "Thickness";
                    label31.Text = "Side";
                    label32.Text = "Length";
                    label45.Visible = true;
                    label30.Visible = true;
                    label44.Visible = true;
                    label43.Visible = true;
                    TxtSp3.Visible = true;
                    TxtSp2.Visible = true;
                    TxtSp1.Visible = true;
                     StrFolderPath = Path.GetDirectoryName(Application.ExecutablePath) + "\\Images\\RectangleTube.jpg";
                    pictureBox1.ImageLocation = StrFolderPath;
                    break;
                case "Channels":
                     label30.Text = "Thickness";
                    label31.Text = "Side";
                    label32.Text = "Length";
                    label45.Visible = true;
                    label30.Visible = true;
                    label44.Visible = true;
                    label43.Visible = true;
                    TxtSp3.Visible = true;
                    TxtSp2.Visible = true;
                    TxtSp1.Visible = true;
                     StrFolderPath = Path.GetDirectoryName(Application.ExecutablePath) + "\\Images\\Channels.jpg";
                    pictureBox1.ImageLocation = StrFolderPath;
                    break;
                case "Square Bar":
                     label30.Text = "Thickness";
                    label31.Text = "Side";
                    label32.Text = "Length";
                    label45.Visible = true;
                    label30.Visible = true;
                    label44.Visible = true;
                    label43.Visible = true;
                    TxtSp3.Visible = true;
                    TxtSp2.Visible = true;
                    TxtSp1.Visible = true;
                    StrFolderPath = Path.GetDirectoryName(Application.ExecutablePath) + "\\Images\\SquareBar.jpg";
                    pictureBox1.ImageLocation = StrFolderPath;
                    break;
                case "Square Tube":
                    label30.Text = "Thickness";
                    label31.Text = "Side";
                    label32.Text = "Length";
                    label45.Visible = true;
                    label30.Visible = true;
                    label44.Visible = true;
                    label43.Visible = true;
                    TxtSp3.Visible = true;
                    TxtSp2.Visible = true;
                    TxtSp1.Visible = true;
                      StrFolderPath = Path.GetDirectoryName(Application.ExecutablePath) + "\\Images\\SquareTube.jpg";
                    pictureBox1.ImageLocation = StrFolderPath;
                    break;

                case "Angles":
                    label30.Text = "Thickness";
                    label31.Text = "Thickness";
                    label32.Text = "Length";
                    label45.Visible = false;
                    label30.Visible = false;
                    label44.Visible = false;
                    label43.Visible = false;
                    TxtSp3.Visible = false;
                    TxtSp2.Visible = false;
                    TxtSp1.Visible = false;
                    StrFolderPath = Path.GetDirectoryName(Application.ExecutablePath) + "\\Images\\Angles.jpg";
                    pictureBox1.ImageLocation = StrFolderPath;
                    break;

                case "Profilling Component":
                     TxtWght.Enabled = true;
                    BtnWeight.Visible = false;
                  //  groupBox4.Visible = false;
                    groupBox4.Visible = true;
                    TxtCalculateWeight1.Enabled = true;
                    TxtCalculateWeight2.Enabled = true;


                    label30.Text = "Thickness";
                    TxtSp3.Visible = true;
                    TxtSp2.Visible = true;
                    TxtSp1.Visible = true;

                    label32.Visible = false;
                    TxtSp7.Visible = false;
                    label34.Visible = false;
                    label33.Visible = false;
                    TxtSp8.Visible = false;
                    TxtSp9.Visible = false;
                    label48.Visible = false;
                    label31.Visible = false;
                    TxtSp4.Visible = false;
                    label47.Visible = false;
                    label46.Visible = false;
                    TxtSp5.Visible = false;
                    TxtSp6.Visible = false;
                    label45.Visible = false;


                    break;
                case "Roll/Coil":
                    TxtWght.Enabled = true;
                    BtnWeight.Visible = false;
                    groupBox4.Visible = false;
                    TxtCalculateWeight1.Enabled = true;
                    TxtCalculateWeight2.Enabled = true;
                    StrFolderPath = Path.GetDirectoryName(Application.ExecutablePath) + "\\Images\\Roll.jpg";
                    pictureBox1.ImageLocation = StrFolderPath;
                    break;
            }
        }

        private void TxtCalculateWeight1_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtCalculateWeight1.Text, e);
        }

        private void TxtCalculateWeight2_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtCalculateWeight2.Text, e);
        }

        private void CmbStd_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbStd.SelectedValue != null)
            {
                bindGradeDrop(CmbStd.SelectedValue.ToString());
            }
            if (CmbStd.SelectedValue != "")
            {
                DataTable dt1 = null;
                dt1 = BL.StandardMaster(CmbStd.Text, "", SWOT_MFG.MdlAuto.StrUserName, "", "SelectDensity","");

                if (dt1.Rows.Count > 0)
                {
                    TxtDensity.Text = dt1.Rows[0]["Density"].ToString();
                }
            }
        }

        private void bindGradeDrop(string stdvalue)
        {
            DataTable dt1 = null;
            dt1 = BL.StandardMaster(stdvalue, "", SWOT_MFG.MdlAuto.StrUserName, "", "SelectGrade","");

            DataRow dr = dt1.NewRow();
            dr["GradeName"] = "Select";
            dr["GradeCode"] = 0;
            dt1.Rows.InsertAt(dr, 0);

            TxtGrade.DataSource = dt1;
            TxtGrade.ValueMember = "GradeCode";
            TxtGrade.DisplayMember = "GradeName";
        }

        private void TxtGrade_Click(object sender, EventArgs e)
        {
            if (TxtGrade.Items.Count <= 1)
           MessageBox.Show("Please select the standard");
        }

        private void ProductDetails_Click(object sender, EventArgs e)
        {

        }

        private void LblProductName_Click(object sender, EventArgs e)
        {

        }

        private void groupBox8_Enter(object sender, EventArgs e)
        {

        }

        private void TxtWarehouseName_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("WareHouse");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemDetails");
            FrmV.ShowDialog(this);
        }

        private void TxtWarehouseName_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("WareHouse");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemDetails");
                FrmV.ShowDialog(this);
            }
            e.Handled = true;
        }

        private void TxtWarehouseName_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("WareHouse");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemDetails");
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

        private void TxtWarehouseName_Enter(object sender, EventArgs e)
        {
            lblware.Visible = true;
        }

        private void TxtWarehouseName_Leave(object sender, EventArgs e)
        {
            lblware.Visible = false;
        }

        private void txtAccountLedger_KeyDown(object sender, KeyEventArgs e)
        {
            if (BtnSubmit.Text!="" )
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("AccountLedger");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemDetails");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
            }
            e.Handled = true;
        }

        private void txtAccountLedger_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Back)
            {
                Callsearch("AccountLedger");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemDetails");
                FrmV.ShowDialog(this);
            }
            else
            {
                txtAccountLedger.Clear();
                e.Handled = true;
            }
        }

        private void txtAccountLedger_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("AccountLedger");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemDetails");
            FrmV.ShowDialog(this);
        }

       

        private void TxtSquaremetre_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(TxtSquaremetre);
        }

        private void TxtSquaremetre_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.AllowNumeric(TxtSquaremetre, e);
        }

        private void FlexWorkCenter_Enter(object sender, EventArgs e)
        {
            if (FlexWorkCenter.ColSel == 1)
            {
                LblHelpWork.Visible = true;
            }
            else
            {
                LblHelpWork.Visible = false;
            }
            if (FlexWorkCenter.Rows.Count > 1)
            {
                LblRowDelWork.Visible = true;
            }
            lblRowInsWork.Visible = true;
        }

        private void FlexWorkCenter_Leave(object sender, EventArgs e)
        {
            if (FlexWorkCenter.ColSel == 1)
            {
                LblHelpWork.Visible = true;
            }
            else
            {
                LblHelpWork.Visible = false;
            }
            lblRowInsWork.Visible = false;
            if (FlexWorkCenter.Rows.Count > 1)
            {
                LblRowDelWork.Visible = true;
            }
            else
            {
                LblRowDelWork.Visible = false;
            }
        }

        private void FlexWorkCenter_MouseDoubleClick(object sender, MouseEventArgs e)
        {
            if (FlexWorkCenter.MouseRow > 0 && FlexWorkCenter.Col > 0)
            {
                if (FlexWorkCenter.ColSel == 1)
                {
                    Callsearch("WorkCenter");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemDetails");
                    FrmV.ShowDialog(this);
                }
            }
        }

        private void FlexWorkCenter_KeyDown(object sender, KeyEventArgs e)
        {
            if (FlexWorkCenter.ColSel == 1)
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("WorkCenter");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemDetails");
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
            if (Convert.ToString(FlexWorkCenter[FlexWorkCenter.Row, FlexWorkCenter.ColSel]) != "")
            {
                if (e.KeyCode == Keys.F2)
                {
                    SW.C1RowDelete(FlexWorkCenter);
                    SW.SWRowHeaderNocomp(FlexWorkCenter);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(FlexWorkCenter);
                SW.SWRowHeaderNocomp(FlexWorkCenter);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlexWorkCenter, FlexWorkCenter.Cols.Count, 13);
            }
        }

        private void FlexWorkCenter_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (FlexWorkCenter.ColSel == 2)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("WorkCenter");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemDetails");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
        }
        private bool workcenter()
        {
            bool check;
            check = true;
            DataTable DtData4 = new DataTable();
            DataTable DtAllocate4=new DataTable();
            DataRow DRow4 = null;
            DtData4.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DtData4.Columns.Add(new DataColumn("WorkCenterCode", typeof(string)));           
            for (int k = 1; k < FlexWorkCenter.Rows.Count; k++)
            {
                if (Convert.ToBoolean(FlexWorkCenter[k , 3]) == true)
                {
                    DRow4 = DtData4.NewRow();
                    DRow4["ItemCode"] = Convert.ToString(FlexWorkCenter[k, 1]);
                    DRow4["WorkCenterCode"] = Convert.ToString(FlexWorkCenter[k , 2]);
                    DtData4.Rows.Add(DRow4);
                    DtAllocate4 = DtData4;
                }
            }
            
            //if (DtData4.Rows.Count == 0)
            //{

            //    check = false;
            //    return check;
            //}

            if(DtData4.Rows.Count >1)
            {
                check = false;
                return check;
            }
            return check;
        }

        private void FlexWorkCenter_Click(object sender, EventArgs e)
        {

        }

        private void TxtCustRev_KeyPress(object sender, KeyPressEventArgs e)
        {
            
        }

        private void tabPage1_Click(object sender, EventArgs e)
        {

        }

        private void CmbGst_SelectedIndexChanged(object sender, EventArgs e)
        {
            //if (CmbGst.Text == "Register")
            //{
            //    Labgst.Visible = true;
            //    txtGst.Visible = true;
            //    label27.Visible = true;
            //    Labarn.Visible = true;
            //    txtArn.Visible = true;
            //    label29.Visible = true;
            //}
            //else
            //{
            //    Labgst.Visible = false;
            //    txtGst.Visible = false;
            //    label27.Visible = false;
            //    Labarn.Visible = false;
            //    txtArn.Visible = false;
            //    label29.Visible = false;
            //}
        }

        private void CmbValuation_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        private void label74_Click(object sender, EventArgs e)
        {

        }

        private void TxtNofoBag_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(TxtNofoBag);
        }

        private void TxtNoOfBin_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(TxtNoOfBin);
        }

        private void TxtNofoBag_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.AllowNumeric(TxtNofoBag, e);
        }

        private void TxtNoOfBin_KeyPress(object sender, KeyPressEventArgs e)
        {
           SW.AllowNumeric(TxtNoOfBin, e);
        }

        private void CmbMatType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbMatType.Text == "Metal")
            {
                CboMatType.Visible = true;
                label29.Visible = true;
            }
            else
            {
                CboMatType.Visible = false;
                label29.Visible = false;
                CboMatType.SelectedIndex = -1;
            }
        }

        private void TxtColor_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Color");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemDetails");
            FrmV.ShowDialog(this);
        }

        private void TxtColor_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Color");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemDetails");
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

        private void TxtColor_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Color");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemDetails");
                FrmV.ShowDialog(this);
            }
            e.Handled = true;
        }

        private void CboMatType_Click(object sender, EventArgs e)
        {
          //  if (CmbMatType.Items.Count <= 1)
               // MessageBox.Show("Please select the Material Type");
        }


        private void FileCopy(string filepath, string Item)
        {
            try
            {
                 DataSet DS = new DataSet();
                         DS = BL.Salessettingscreen("Selecthd", "");
                           int row = DS.Tables[0].Rows.Count;
                           if (row > 0)
                           {
                               if (Convert.ToString(DS.Tables[0].Rows[0]["AttchDoc"]) == "1")
                               {

                                   if (Convert.ToString(filepath) != "")
                                   {
                                       //string com = TxtLocationCode.Text + TxtInsNo.Text + '-' + TxtAccYear.Text;
                                       string sp = filepath;
                                       string[] sps;
                                       sps = sp.Split(".".ToCharArray());
                                       string fileName = Item.Replace("/", "-");

                                       string sourcePath = filepath;
                                       string targetPath = MdlAuto.IMAGEPATH;
                                       string sourceFile = System.IO.Path.Combine(sourcePath);
                                       UplodeFile = System.IO.Path.Combine(sourcePath);
                                       string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());
                                       if (!System.IO.Directory.Exists(targetPath))
                                       {
                                           System.IO.Directory.CreateDirectory(targetPath);
                                       }
                                       UplodeFile = destFile;
                                       string ExsitFile = MdlAuto.IMAGEPATH + fileName + "." + sps.Last();
                                       string File = Path.GetFileName(ExsitFile);

                                       //if (File == fileName + "." + sps.Last())
                                       //{
                                       //    try
                                       //    {
                                       //        System.IO.File.Delete(ExsitFile);
                                       //    }
                                       //    catch (IOException iox)
                                       //    {
                                       //        Console.WriteLine(iox.Message);
                                       //    }
                                       //}
                                       System.IO.File.Copy(sourceFile, destFile, true);
                                   }
                               }
                               else
                               {

                                   if (Convert.ToString(filepath) != "")
                                   {
                                       //string com = TxtLocationCode.Text + TxtInsNo.Text + '-' + TxtAccYear.Text;
                                       string sp = filepath;
                                       string[] sps;
                                       sps = sp.Split(".".ToCharArray());
                                       string fileName = Item.Replace("/", "-");

                                       string sourcePath = filepath;
                                       string targetPath = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "Attached Documents\\ItemMaster";

                                       //string targetPath = MdlAuto.IMAGEPATH;
                                       string sourceFile = System.IO.Path.Combine(sourcePath);
                                       UplodeFile = System.IO.Path.Combine(sourcePath);
                                       string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                                       //if (!System.IO.Directory.Exists(targetPath))
                                       if (!System.IO.Directory.Exists(targetPath))
                                       {
                                           System.IO.Directory.CreateDirectory(targetPath);
                                       }
                                       UplodeFile = destFile;

                                       string ExsitFile = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "Attached Documents\\ItemMaster\\" + fileName + "." + sps.Last();
                                       // string ExsitFile = MdlAuto.IMAGEPATH + fileName + "." + sps.Last();
                                       string File = Path.GetFileName(ExsitFile);

                                       //if (File == fileName + "." + sps.Last())
                                       //{
                                       //    try
                                       //    {
                                       //        System.IO.File.Delete(ExsitFile);
                                       //    }
                                       //    catch (IOException iox)
                                       //    {
                                       //        Console.WriteLine(iox.Message);
                                       //    }
                                       //}
                                       System.IO.File.Copy(sourceFile, destFile, true);
                                   }
                               }
                           }
                           else
                           {

                               if (Convert.ToString(filepath) != "")
                               {
                                   //string com = TxtLocationCode.Text + TxtInsNo.Text + '-' + TxtAccYear.Text;
                                   string sp = filepath;
                                   string[] sps;
                                   sps = sp.Split(".".ToCharArray());
                                   string fileName = Item.Replace("/", "-");

                                   string sourcePath = filepath;
                                   string targetPath = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "Attached Documents\\ItemMaster";

                                   //string targetPath = MdlAuto.IMAGEPATH;
                                   string sourceFile = System.IO.Path.Combine(sourcePath);
                                   UplodeFile = System.IO.Path.Combine(sourcePath);
                                   string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                                   //if (!System.IO.Directory.Exists(targetPath))
                                   if (!System.IO.Directory.Exists(targetPath))
                                   {
                                       System.IO.Directory.CreateDirectory(targetPath);
                                   }
                                   UplodeFile = destFile;

                                   string ExsitFile = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "Attached Documents\\ItemMaster\\" + fileName + "." + sps.Last();
                                   // string ExsitFile = MdlAuto.IMAGEPATH + fileName + "." + sps.Last();
                                   string File = Path.GetFileName(ExsitFile);

                                   //if (File == fileName + "." + sps.Last())
                                   //{
                                   //    try
                                   //    {
                                   //        System.IO.File.Delete(ExsitFile);
                                   //    }
                                   //    catch (IOException iox)
                                   //    {
                                   //        Console.WriteLine(iox.Message);
                                   //    }
                                   //}
                                   System.IO.File.Copy(sourceFile, destFile, true);
                               }
                           }
            }
            catch (System.IO.IOException e)
            {
                Console.WriteLine(e.Message);
                return;
            }
        }


        //private void FileCopy(string filepath, string Item)
        //{
        //    try
        //    {
        //        if (Convert.ToString(filepath) != "")
        //        {
        //            //string com = TxtLocationCode.Text + TxtInsNo.Text + '-' + TxtAccYear.Text;
        //            string sp = filepath;
        //            string[] sps;
        //            sps = sp.Split(".".ToCharArray());
        //            string fileName = Item.Replace("/", "-");

        //            string sourcePath = filepath;
        //            string targetPath = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "Attached Documents\\ItemMaster";

        //            //string targetPath = MdlAuto.IMAGEPATH;
        //            string sourceFile = System.IO.Path.Combine(sourcePath);
        //            UplodeFile = System.IO.Path.Combine(sourcePath);
        //            string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

        //            //if (!System.IO.Directory.Exists(targetPath))
        //            if (!System.IO.Directory.Exists(targetPath))
        //            {
        //                System.IO.Directory.CreateDirectory(targetPath);
        //            }
        //////            UplodeFile = destFile;

        //            string ExsitFile = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "Attached Documents\\ItemMaster\\" + fileName + "." + sps.Last();
        //            // string ExsitFile = MdlAuto.IMAGEPATH + fileName + "." + sps.Last();
        //            string File = Path.GetFileName(ExsitFile);

        //            //if (File == fileName + "." + sps.Last())
        //            {
        //                try
        //                {
        //                    System.IO.File.Delete(ExsitFile);
        //                }
        //                catch (IOException iox)
        //                {
        //                    Console.WriteLine(iox.Message);
        //                }
        //            }
        //            System.IO.File.Copy(sourceFile, destFile, true);
        //        }
        //    }
        //    catch (System.IO.IOException e)
        //    {
        //        Console.WriteLine(e.Message);
        //        return;
        //    }
        //}

        //private void BtnBrowse1_Click(object sender, EventArgs e)
        //{
        //    if (Convert.ToString(TxtItemcode.Text) != "")
        //    {
        //        DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
        //        if (result == DialogResult.OK) // Test result.
        //        {
        //            string file = openFileDialog1.FileName;
        //            String filename = DialogResult.ToString();
        //            TxtFile1.Text = file;
        //            FileExtension = Path.GetExtension(Convert.ToString(TxtFile1.Text));
        //        }
        //    }
        //}

      

        private void BtnPreview1_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtItemcode.Text) != "")
            {
                if (Convert.ToString(TxtFile1.Text) != "")
                {
                    System.Diagnostics.Process.Start(Convert.ToString(TxtFile1.Text));
                }
            }
        }

        private void BtnUpload_Click_1(object sender, EventArgs e)
        {
            if (TxtFile1.Text != "")
            {
                String Path = Convert.ToString(TxtFile1.Text);
                string item = Convert.ToString(TxtItemcode.Text);
                FileCopy(Path, item);
                TxtFile1.Text = Convert.ToString(UplodeFile);
            }
            if (TxtFile2.Text != "")
            {
                String Path = Convert.ToString(TxtFile2.Text);
                string item = Convert.ToString(TxtItemcode.Text);
                FileCopy(Path, item);
                TxtFile2.Text = Convert.ToString(UplodeFile);
            }
            if (TxtFile3.Text != "")
            {
                String Path = Convert.ToString(TxtFile3.Text);
                string item = Convert.ToString(TxtItemcode.Text);
                FileCopy(Path, item);
                TxtFile3.Text = Convert.ToString(UplodeFile);
            }

        }

        private void BtnBrowse2_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtItemcode.Text) != "")
            {
                DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
                if (result == DialogResult.OK) // Test result.
                {
                    string file = openFileDialog1.FileName;
                    String filename = DialogResult.ToString();
                    TxtFile2.Text = file;
                    FileExtension = Path.GetExtension(Convert.ToString(TxtFile2.Text));
                }
            }
        }

        private void BtnPreview2_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtItemcode.Text) != "")
            {
                if (Convert.ToString(TxtFile2.Text) != "")
                {
                    System.Diagnostics.Process.Start(Convert.ToString(TxtFile2.Text));
                }
            }
        }

        private void BtnBrowse3_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtItemcode.Text) != "")
            {
                DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
                if (result == DialogResult.OK) // Test result.
                {
                    string file = openFileDialog1.FileName;
                    String filename = DialogResult.ToString();
                    TxtFile3.Text = file;
                    FileExtension = Path.GetExtension(Convert.ToString(TxtFile3.Text));
                }
            }
        }

        private void BtnPreview3_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtItemcode.Text) != "")
            {
                if (Convert.ToString(TxtFile3.Text) != "")
                {
                    System.Diagnostics.Process.Start(Convert.ToString(TxtFile3.Text));
                }
            }
        }

        private void GrdFeasibilityRev_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdFeasibilityRev.CurrentCell.ColumnIndex == 2)
            {

                //if (Convert.ToString(GrdFeasibilityRev.CurrentRow.Cells[0].Value) != "")
                //{
                    DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
                    if (result == DialogResult.OK) // Test result.
                    {
                        string file = openFileDialog1.FileName;
                        String filename = DialogResult.ToString();
                        GrdFeasibilityRev.CurrentRow.Cells[4].Value = file;
                        FileExtension = Path.GetExtension(Convert.ToString(GrdFeasibilityRev.CurrentRow.Cells[4].Value));


                    }
               // }
            }


            else if (GrdFeasibilityRev.CurrentCell.ColumnIndex == 3)
                {

                if (Convert.ToString(GrdFeasibilityRev.CurrentRow.Cells[0].Value) != "")
                {
                    //if (BtnSubmit.Text == "&Update")
                    //{
                    DataSet DS = new DataSet();
                         DS = BL.Salessettingscreen("Selecthd", "");
                           int row = DS.Tables[0].Rows.Count;
                           if (row > 0)
                           {
                               if (Convert.ToString(DS.Tables[0].Rows[0]["AttchDoc"]) == "1")
                               {
                                   if (Convert.ToString(GrdFeasibilityRev.CurrentRow.Cells[4].Value) != "")
                                   {
                                       string PAth = Convert.ToString(GrdFeasibilityRev.CurrentRow.Cells[4].Value);
                                       string targetURL = "http:" + PAth;
                                       System.Diagnostics.Process.Start(targetURL);
                                       //System.Diagnostics.Process.Start(Convert.ToString(GrdFeasibilityRev.CurrentRow.Cells[4].Value));
                                   }
                               }
                               else
                               {
                                   System.Diagnostics.Process.Start(Convert.ToString(GrdFeasibilityRev.CurrentRow.Cells[4].Value));
                               }
                           }
                           else
                           {
                               System.Diagnostics.Process.Start(Convert.ToString(GrdFeasibilityRev.CurrentRow.Cells[4].Value));
                           }
                    //   }
                }

            }
        }

        private void GrdFeasibilityRev_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdFeasibilityRev, 0, 13);
                }
                if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdFeasibilityRev);
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdFeasibilityRev.Rows.Insert(GrdFeasibilityRev.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdFeasibilityRev);
                //SW.CopyAndPaste(GrdFeasibilityRev, e);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void InnerDataDel(DataTable DT1)
        {
            try
            {

                string VntGrnNo;
                VntGrnNo = TxtItemcode.Text;
                //string CategoryCode =
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {

                        string ItemCode = TxtItemcode.Text;

                        if ((DtData5.Rows[j - 1]["ItemCode"].ToString() == TxtItemcode.Text))
                        {
                            DtData5.Rows.Remove(DtData5.Rows[j - 1]);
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

        private void button4_Click(object sender, EventArgs e)
        {

            for (int i = 0; i < GrdFeasibilityRev.RowCount - 1; i++)
            {
                String Path = Convert.ToString(GrdFeasibilityRev.Rows[i].Cells[4].Value);
                string item = TxtInnerPartCode.Text + "-" + Convert.ToString(GrdFeasibilityRev.Rows[i].Cells[0].Value);
                FileCopy(Path, item);
                GrdFeasibilityRev.Rows[i].Cells[4].Value = Convert.ToString(UplodeFile);
            }
            InnerDataDel(DtData5);
            for (int i = 0; i < GrdFeasibilityRev.RowCount - 1; i++)
            {
                DRow5 = DtData5.NewRow();
                //int CurrentRow = GrdCustEnq.RowCount;
                TxtInnerPartCode.Text = TxtItemcode.Text;
                TxtInnerPartName.Text = TxtItemName.Text;
                DRow5["ItemCode"] = TxtInnerPartCode.Text;
                DRow5["ItemName"] = TxtInnerPartName.Text;
                DRow5["DocNo"] = Convert.ToString(GrdFeasibilityRev.Rows[i].Cells[0].Value);
                DRow5["DocName"] = Convert.ToString(GrdFeasibilityRev.Rows[i].Cells[1].Value);
                DRow5["DocUpload"] = Convert.ToString(GrdFeasibilityRev.Rows[i].Cells[4].Value);
                DRow5["SINO"] = Convert.ToInt32(i + 1);
                DtData5.Rows.Add(DRow5);
                DtAllocate5 = DtData5;
            }

            SW.SWRowHeaderNo(GrdFeasibilityRev);
          
            TbCtrlSupplier.Visible = true;
            groupBox1.Visible = true;
            groupBox2.Visible = false;

        }

        private void DisplayEnquiryUpload()
        {

          
        }

        private void button3_Click(object sender, EventArgs e)
        {
            TbCtrlSupplier.Visible = true;
            PnlExcaelUpLoad.Visible = false;
            TxtInnerPartCode.ReadOnly = true;
            TxtInnerPartName.ReadOnly = true;
            GrdFeasibilityRev.Rows.Clear();
            GrdFeasibilityRev.RowCount = 1;
            GrdFeasibilityRev.ReadOnly = false;
        }

        private void ChkApproval_CheckedChanged(object sender, EventArgs e)
        {
           // ChkApproval
        }

        private void TxtCostCenter_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("CostCenter");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemDetails");
            FrmV.ShowDialog(this);
        }

        private void TxtCostCenter_KeyDown(object sender, KeyEventArgs e)
        {
            if (BtnSubmit.Text != "")
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("CostCenter");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemDetails");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
            }
            e.Handled = true;
        }

        private void TxtCostCenter_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Back)
            {
                Callsearch("CostCenter");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemDetails");
                FrmV.ShowDialog(this);
            }
            else
            {
                txtAccountLedger.Clear();
                e.Handled = true;
            }
        }

        private void TxtCostCenter_Enter(object sender, EventArgs e)
        {
            label87.Visible = true;
        }

        private void TxtCostCenter_Leave(object sender, EventArgs e)
        {
            label87.Visible = false;
        }

        private void button5_Click(object sender, EventArgs e)
        {
            TxtAttach.Clear();
            DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
            if (result == DialogResult.OK) // Test result.
            {
                string file = openFileDialog1.FileName;
                String filename = DialogResult.ToString();
                TxtAttach.Text = file;
                FileExtension = Path.GetExtension(Convert.ToString(TxtAttach.Text));
            }
        }

        private void DTP3_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                string Date1 = SW.SWDateNow().ToString("hh:mm:ss");
                TxtDrwRevDt.Text = Convert.ToDateTime(DTP3.Text).ToString("dd/MM/yyyy") + " " + Date1;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ChkRevNo_CheckedChanged(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Update")
            {

                if (ChkRevNo.Checked == true)
                {
                    TxtDrwRevNo.ReadOnly = false;
                }
                else
                {
                    TxtDrwRevNo.ReadOnly = true;
                }
            }
        }

        private void TxtDrwRevNo_TextChanged(object sender, EventArgs e)
        {
            //if (ChkRevNo.Checked == true)
            //{
            //    TxtDrwRevNo.ReadOnly = false;
            //}
            //else
            //{
            //    TxtDrwRevNo.ReadOnly = true;
            //}
        }

        private void groupBox10_Enter(object sender, EventArgs e)
        {

        }

        private void TxtDrwRevNo_KeyDown(object sender, KeyEventArgs e)
        {
           
        }

        private void TxtDrwRevNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (BtnSubmit.Text == "&Update")
            {
                if (ChkRevNo.Checked == false)
                {
                    TxtDrwRevNo.ReadOnly = true;
                    MessageBox.Show("Please Click the Revision", SW.strCompanyName);
                    return;
                }
                else
                {
                    TxtDrwRevNo.ReadOnly = false;
                }
            }
        }

        private void cmpinspReq_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (cmpinspReq.Text == "YES")
            {
                label96.Visible = true;
                CmpTestCerti.Visible = true;
            }
            else
            {
                label96.Visible = false;
                CmpTestCerti.Visible = false;
            }
        }

        private void TxtDrwRevDt_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtDrwRevDt);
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

        private void CmbMould_Enter(object sender, EventArgs e)
        {
            try
            {
                String StrGradeName = "";
                CmbMould.Items.Clear();
                DataTable Dt = new DataTable();
                Dt = BL.SelectItemDetails("", "FillModelName", "", "", "", "", "");
                if (Dt.Rows.Count > 0)
                {
                    for (int i = 0; i < Dt.Rows.Count; i++)
                    {
                        StrGradeName = Dt.Rows[i]["ModelName"].ToString();

                        if (StrGradeName != "" && StrGradeName != null)
                        {
                            CmbMould.Items.Add(StrGradeName);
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

        private void CmbMould_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int ascii = Convert.ToInt16(e.KeyCode);
                if (ascii != 38 && ascii != 40)
                {
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void CmbMould_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        public void Category()
        {
            DataTable dt45 = new DataTable();
            dt45 = BL.SelectItemDetails("", "MaterialType", "", "", "", "", "");
            if (dt45.Rows.Count > 0)
            {
                CmbCategory.Items.Clear();
                CmbCategory.Items.Add("Select");
                for (int i = 0; i < dt45.Rows.Count; i++)
                {
                    CmbCategory.Items.Add(dt45.Rows[i]["MainGroupName"].ToString());
                }
                //CmbMatType.Enabled = true;
                CmbCategory.Text = "Select";
            }
        }

        private void CmbCategory_SelectedIndexChanged(object sender, EventArgs e)
        {
           

        }

        private void CmbCategory_SelectedValueChanged(object sender, EventArgs e)
        {

        }

        private void lblCustPartNo_Click(object sender, EventArgs e)
        {

        }

        private void TxtCustPartNo_TextChanged_1(object sender, EventArgs e)
        {
            //dt = BL.SelectItemDetails("", "FillCustPartNo", "", "", "", "", "");
          
        }

        private void TxtCustPartNo_Leave_1(object sender, EventArgs e)
        {
            if (TxtCustPartNo.Text!="")
            {
            dt = BL.SelectItemDetails(TxtCustPartNo.Text, "FillCustPartNo", "", "", "", "", "");
            if (dt.Rows.Count > 0)
            {
               
                MessageBox.Show("Customer Part No Already Exists.", "Information",
                MessageBoxButtons.OK, MessageBoxIcon.Information);
                TxtCustPartNo.Clear();
                TxtCustPartNo.Focus();
                TxtCustPartNo.SelectAll();
                return;
            }
            }
        }

    }
}


