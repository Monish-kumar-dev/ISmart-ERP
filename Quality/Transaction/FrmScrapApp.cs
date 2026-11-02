using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;


namespace SWOT_MFG
{
    public partial class FrmScrapApp : Form
    {
        SWOTCommon SW = new SWOTCommon();
        SWOTCommonNew SW1 = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        int _intIncNo;
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;

        public FrmScrapApp()
        {
            InitializeComponent();
        }

        private void CodeGen()
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (TxtlocationCode.Text != "")
                    {
                        _intIncNo = SW.SWGetMaxCode1("Tbl_ScrapAppHd", "IncNo", "LocationCode", TxtlocationCode.Text, "AccYear", SWOT_MFG.MdlAuto.StrAccYear);
                        TxtEntryNo.Text = Convert.ToString(String.Format("{0:D5}", _intIncNo));
                        TxtEntryDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        DTP1.Value = DateTime.Now;
                        if (SW.SWValidateDate(Convert.ToDateTime(TxtEntryDate.Text).ToString("MM/dd/yyyy")) == false)
                        {
                            TxtEntryDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                        }
                        TxtAccYear.Text = Convert.ToString(SW.STGenAccYear());
                    }
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            //int Count = 0;
            //int RowCount = GrdScrapApp.Rows.Count - 3;
            //int j = 2, i = 0;
            //while (j < RowCount - 1)
            //{
            //    if (Convert.ToBoolean(GrdScrapApp[j + 1, 16]) != true)
            //    {
            //        Count = Count + 1;
            //        j = j + 1;
            //    }
            //    else
            //    {
            //        j = j + 1;
            //    }
            //}
            //if (RowCount != Count + 1)
            //{
            //    while (i < RowCount - 1)
            //    {
            //        if (Convert.ToBoolean(GrdScrapApp[i + 1, 16]) != true)
            //        {
            //            GrdScrapApp.Rows.Remove(GrdScrapApp.Rows[i + 1]);
            //            RowCount = GrdScrapApp.Rows.Count;
            //            SW.SWRowHeaderNocomp(GrdScrapApp);
            //        }
            //        else
            //        {
            //            i = i + 1;
            //        }
            //    }
            //}
            //else
            //{
            //    MessageBox.Show("Select Any one to Approval");
            //    GrdScrapApp.Col = 17;
            //    return;
            //}
            if (BtnSubmit.Text == "&Submit")
            {
                StrAction = "Save";
                SW.SWTxtBoxReadOnlyFalse(this);
                SW.SetFunctionalrights("Quality", "Scrap Approval");
                SW.SWFormButtonStatus(this, StrAction);
                BtnSubmit.Text = "&Submit";
                GrdScrapApp.Enabled = true;
                if (TxtlocationCode.Text == "")
                {
                    MessageBox.Show("Location Code should not be empty");
                    return;
                }

                if (GrdScrapApp[GrdScrapApp.Row, 13] == "")
                {
                    MessageBox.Show("Scrap Item Code Should not be empty");
                    return;
                }
                if (SW.ValidateForm(this))
                {
                    //if (SW.SWFlxGridValidate(GrdScrapApp))
                    //{
                    for (int i = 0; i < GrdScrapApp.Rows.Count - 2; i++)
                    {
                        //DRow = DtData.NewRow();
                        String Approved = Convert.ToString(GrdScrapApp[i + 2, 18]);
                        String ChkApproved;
                        if (Approved == "True")
                        {
                            ChkApproved = "1";
                        }
                        else
                        {
                            ChkApproved = "0";
                        }
                        if (ChkApproved == "1")
                        {
                            if (string.IsNullOrEmpty(Convert.ToString(GrdScrapApp[i + 2, 12])))
                            {
                                return;
                            }
                        }
                    }
                    if (MessageBox.Show("Do you want to Save the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        ChangeRecord(StrAction);
                        //DisplayLock();
                    }
                    //}
                }
            }
        }
        private void FillGrid()
        {
            //GrdRecp1.Rows.Clear();
            DataTable dt = new DataTable();
            dt = BL.ScrapAppSelect("FillGrid", "", "", "", "", CurrentPageIndex.ToString(), CmbPageSize.Text);

            int row = dt.Rows.Count;
            if (row > 0)
            {
                GrdSSuppEnq.DataSource = dt;
                SW.SWRowHeaderNocomp(GrdSSuppEnq);
            }
            else
            {
                GrdSSuppEnq.DataSource = dt;
                GrdSSuppEnq.Refresh();
            }
           /* GrdSSuppEnq.Rows.Count = 1;
            for (int i = 0; i < dt.Rows.Count; i++)
            {
                GrdSSuppEnq.Rows.Add();
                //GrdSSuppEnq[i + 1, 0] = dt.Rows[i]["RowNumber"].ToString();
                GrdSSuppEnq[i + 1, 1] = dt.Rows[i]["EntryNo"].ToString();
                GrdSSuppEnq[i + 1, 2] = Convert.ToDateTime(dt.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                GrdSSuppEnq[i + 1, 3] = dt.Rows[i]["ItemCode"].ToString();
                GrdSSuppEnq[i + 1, 4] = SW.SWGet_Name("ItemName", "Tbl_itemhd", "Itemcode", dt.Rows[i]["ItemCode"].ToString());
                GrdSSuppEnq[i + 1, 5] = dt.Rows[i]["ScrapItemCode"].ToString();
                GrdSSuppEnq[i + 1, 6] = dt.Rows[i]["ScrapItemName"].ToString();
          
            } */
           
        }

        private void FillGrid1()
        {
             
            DataTable dt = new DataTable();
            dt = BL.ScrapAppSelect("FillGrid1", "", "", "", "", "", "");

            int row = dt.Rows.Count;
            if (row > 0)
            {
                GrdSSuppEnq.DataSource = dt;
                SW.SWRowHeaderNocomp(GrdSSuppEnq);
            }
            else
            {
                GrdSSuppEnq.DataSource = dt;
                GrdSSuppEnq.Refresh();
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
        }
        private void InsertTable(string FlagType)
        {
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataRow DRow = null;

            string EntryNo = TxtlocationCode.Text + TxtEntryNo.Text + '/' + TxtAccYear.Text;

            DtData.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("TransNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("TransDate", typeof(string)));
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("ScrapQty", typeof(double)));
            DtData.Columns.Add(new DataColumn("UnitWeight", typeof(double)));
            DtData.Columns.Add(new DataColumn("UnitPrice", typeof(double)));
            DtData.Columns.Add(new DataColumn("TotalValue", typeof(double)));
            DtData.Columns.Add(new DataColumn("ScrapWeight", typeof(double)));
            DtData.Columns.Add(new DataColumn("ScrapUnitPrice", typeof(double)));
            DtData.Columns.Add(new DataColumn("TotalScrapValue", typeof(double)));
            DtData.Columns.Add(new DataColumn("ScrapItemCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("ScrapItemName", typeof(string)));
            DtData.Columns.Add(new DataColumn("TotalLoss", typeof(double)));
            DtData.Columns.Add(new DataColumn("ScrapReason", typeof(string)));
            DtData.Columns.Add(new DataColumn("TransactionType", typeof(string)));
            DtData.Columns.Add(new DataColumn("Approval", typeof(string)));
            DtData.Columns.Add(new DataColumn("Qty", typeof(double)));
            DtData.Columns.Add(new DataColumn("SINo", typeof(int)));
            DtData.Columns.Add(new DataColumn("JobCardNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("Type", typeof(string)));

            for (int i = 0; i < GrdScrapApp.Rows.Count - 2; i++)
            {
                DRow = DtData.NewRow();
                String Approved = Convert.ToString(GrdScrapApp[i + 2, 18]);
                String ChkApproved;
                if (Approved == "True")
                {
                    ChkApproved = "1";
                }
                else
                {
                    ChkApproved = "0";
                }
                if (ChkApproved == "1")
                {
                    DRow["EntryNo"] = EntryNo;
                    DRow["TransactionType"] = Convert.ToString(GrdScrapApp[i + 2, 0]);
                    DRow["TransNo"] = Convert.ToString(GrdScrapApp[i + 2, 1]);
                    DRow["TransDate"] = Convert.ToString(GrdScrapApp[i + 2, 2]);
                    DRow["ItemCode"] = Convert.ToString(GrdScrapApp[i + 2, 3]);
                    DRow["ScrapQty"] = Convert.ToDouble(GrdScrapApp[i + 2, 6]);
                    DRow["UnitWeight"] = Convert.ToDouble(GrdScrapApp[i + 2, 7]);
                    DRow["UnitPrice"] = Convert.ToDouble(GrdScrapApp[i + 2, 8]);
                    DRow["TotalValue"] = Convert.ToDouble(GrdScrapApp[i + 2, 9]);
                    DRow["ScrapWeight"] = Convert.ToDouble(GrdScrapApp[i + 2, 10]);
                    DRow["ScrapUnitPrice"] = Convert.ToDouble(GrdScrapApp[i + 2, 11]);
                    DRow["TotalScrapValue"] = Convert.ToDouble(GrdScrapApp[i + 2, 12]);
                    DRow["ScrapItemCode"] = Convert.ToString(GrdScrapApp[i + 2, 13]);
                    DRow["ScrapItemName"] = Convert.ToString(GrdScrapApp[i + 2, 14]);
                    DRow["TotalLoss"] = Convert.ToDouble(GrdScrapApp[i + 2, 15]);
                    DRow["ScrapReason"] = Convert.ToString(GrdScrapApp[i + 2, 16]);
                    DRow["Qty"] = Convert.ToDouble(GrdScrapApp[i + 2, 17]);
                    DRow["Approval"] = ChkApproved;
                    DRow["SINo"] = Convert.ToInt32(i + 1);
                    DRow["JobCardNo"] = Convert.ToString(GrdScrapApp[i + 2, 19]);
                    DRow["Type"] = Convert.ToString(GrdScrapApp[i + 2, 20]);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }
            }
           
            DtInsert = BL.ScrapApp(EntryNo, TxtEntryDate.Text, TxtEntryNo.Text, TxtAccYear.Text, SWOT_MFG.MdlAuto.StrUserName,
            (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), TxtPrepBy.Text, TxtlocationCode.Text, CmbTransType.Text, FlagType, DtAllocate);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                GrdScrapApp.Rows.Count = 1;
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                BtnSubmit.Text = "&Submit";
                //DisplayLock();
                //CmbType.Text = "Select";
                SW.SetFunctionalrights("Quality", "Scrap Approval");
                SW.SWFormButtonStatus(this, StrAction);
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            GrdScrapApp.Rows.Count = 1;
            TxtlocationCode.Clear();
            TxtLocationName.Clear();
            TxtEntryNo.Clear();
            TxtEntryDate.Clear();
            //DisplayLock();
            CmbTransType.SelectedIndex = -1;
            TxtPrepBy.Text = MdlAuto.StrUserName;
            //CmbType.Text = "Select";
        }

        private void DisplayLock()
        {

            string  Reason="";
            GrdScrapApp.Rows.Count = 2;
            GrdScrapApp.Rows.Fixed = 2;
            GrdScrapApp.Cols.Count = 21;

            GrdScrapApp.AllowMerging = AllowMergingEnum.RestrictCols;
            GrdScrapApp.AllowDragging = AllowDraggingEnum.Both;
            GrdScrapApp.AllowFreezing = AllowFreezingEnum.Both;

            GrdScrapApp.Rows[0].AllowMerging = true;
            GrdScrapApp.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

            for (int i = 0; i < 9; i++)
            {
                GrdScrapApp[0, i] = "ITEM DETAILS";
            }
            GrdScrapApp[0, 10] = "SCRAP DETAILS";
            GrdScrapApp[0, 11] = "SCRAP DETAILS";
            GrdScrapApp[0, 12] = "SCRAP DETAILS";
            GrdScrapApp[0, 13] = "SCRAP DETAILS";
            GrdScrapApp[0, 14] = "SCRAP DETAILS";

            GrdScrapApp.Cols[0].StyleNew.BackColor = Color.Lavender;
            GrdScrapApp.Cols[1].StyleNew.BackColor = Color.LemonChiffon;
            GrdScrapApp.Cols[2].StyleNew.BackColor = Color.LemonChiffon;
         
            GrdScrapApp.Cols[3].StyleNew.BackColor = Color.LemonChiffon;
            GrdScrapApp.Cols[4].StyleNew.BackColor = Color.LemonChiffon;
            GrdScrapApp.Cols[5].StyleNew.BackColor = Color.LemonChiffon;
            GrdScrapApp.Cols[6].StyleNew.BackColor = Color.LemonChiffon;
            GrdScrapApp.Cols[7].StyleNew.BackColor = Color.LemonChiffon;
            GrdScrapApp.Cols[8].StyleNew.BackColor = Color.LemonChiffon;
            GrdScrapApp.Cols[9].StyleNew.BackColor = Color.LemonChiffon;

            GrdScrapApp.Cols[10].StyleNew.BackColor = Color.LightBlue;
            GrdScrapApp.Cols[11].StyleNew.BackColor = Color.LightBlue;
            GrdScrapApp.Cols[12].StyleNew.BackColor = Color.LightBlue;
            GrdScrapApp.Cols[13].StyleNew.BackColor = Color.LightBlue;
            GrdScrapApp.Cols[14].StyleNew.BackColor = Color.LightBlue;

            GrdScrapApp.Cols[15].StyleNew.BackColor = Color.Lavender;
            GrdScrapApp.Cols[16].StyleNew.BackColor = Color.Lavender;
            GrdScrapApp.Cols[17].StyleNew.BackColor = Color.Lavender;
            GrdScrapApp.Cols[13].AllowEditing = false;
            GrdScrapApp.Cols[7].AllowEditing = true;
            GrdScrapApp.Cols[8].AllowEditing = true;
            GrdScrapApp.Cols[10].AllowEditing = true;
            GrdScrapApp.Cols[11].AllowEditing = true;

            GrdScrapApp[1, 0] = "Transaction Type";
            GrdScrapApp[1, 1] = "Entry No";
            GrdScrapApp[1, 2] = "Entry Date";
            GrdScrapApp[1, 3] = "Item Code";
            GrdScrapApp[1, 4] = "Item Name";
            GrdScrapApp[1, 5] = "Customer Part No";
            GrdScrapApp[1, 6] = "Scrap Qty";
            GrdScrapApp[1, 7] = "Unit Weight";
            GrdScrapApp[1, 8] = "Unit Price";
            GrdScrapApp[1, 9] = "Total Value";
            GrdScrapApp[1, 10] = "Scrap Weight";
            GrdScrapApp[1, 11] = "Unit Price";
            GrdScrapApp[1, 12] = "Total Scrap Value";
            GrdScrapApp[1, 13] = "Scrap Item Code";
            GrdScrapApp[1, 14] = "Scrap Item Name";
            GrdScrapApp[1, 15] = "Total Loss";
            GrdScrapApp[1, 16] = "Scrap Reason";
            GrdScrapApp[1, 17] = "Qty";
            GrdScrapApp[1, 18] = "Approval";
            GrdScrapApp[1, 19] = "JobCardNo";
            GrdScrapApp[1, 20] = "Type";
            String invoiceRate="0.00";
            String invoiceRateNew;

            DataTable DT1 = BL.ScrapAppSelect("Rate",MdlAuto.StrAccYear, TxtlocationCode.Text, "", CmbTransType.Text, "", "");
             if (DT1.Rows.Count > 0)
             {
                 invoiceRate = DT1.Rows[0]["Rate"].ToString();
             }
             
            GrdScrapApp.Rows.Count = 2;
            DataTable DT = BL.ScrapAppSelect("Approval", MdlAuto.StrAccYear, TxtlocationCode.Text, "", CmbTransType.Text, "", "");
            if (DT.Rows.Count > 0)
            {
                for (int i = 0; i < DT.Rows.Count; i++)
                {

                    GrdScrapApp.Cols[7].AllowEditing = true;
                    GrdScrapApp.Cols[8].AllowEditing = true;
                    GrdScrapApp.Cols[10].AllowEditing = true;
                    GrdScrapApp.Cols[11].AllowEditing = true;

                    GrdScrapApp.Rows.Add();

                    //if (Reason != DT.Rows[i]["EntryNo"].ToString())
                    //{
                        GrdScrapApp[GrdScrapApp.Rows.Count - 1, 0] = DT.Rows[i]["Flag"].ToString();
                        GrdScrapApp[GrdScrapApp.Rows.Count - 1, 1] = DT.Rows[i]["EntryNo"].ToString();
                        GrdScrapApp[GrdScrapApp.Rows.Count - 1, 2] = Convert.ToDateTime(DT.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                        GrdScrapApp[GrdScrapApp.Rows.Count - 1, 3] = DT.Rows[i]["ItemCode"].ToString();

                        GrdScrapApp[GrdScrapApp.Rows.Count - 1, 4] = SW.SWGet_Name("ItemName", "ViwItemAllDetails", "ItemCode", DT.Rows[i]["ItemCode"].ToString());
                        GrdScrapApp[GrdScrapApp.Rows.Count - 1, 5] = SW.SWGet_Name("CustomerPartNo", "ViwItemAllDetails", "ItemCode", DT.Rows[i]["ItemCode"].ToString());
                        GrdScrapApp[GrdScrapApp.Rows.Count - 1, 6] = DT.Rows[i]["ScrapQty"].ToString();
                        //string d = SW.SWGet_Name("WeightQty", "Tbl_ItemHd", "ItemCode", DT.Rows[i]["ItemCode"].ToString());
                        string d = SW.SWGet_Name("Weight", "Tbl_FlowProcessDt", "ItemCode", DT.Rows[i]["ItemCode"].ToString());
                        double e = 0.0;
                        double invoicerate1 = 0.0;
                        double unitweight = Convert.ToDouble(DT.Rows[i]["ScrapQty"].ToString());
                        if (d != "" && d != null && d != "0.000")
                        {
                            e = Convert.ToDouble(d);
                        }
                        else
                        {
                            DataTable DT2 = BL.ScrapAppSelect("UnitWeightCalc", "", TxtlocationCode.Text, DT.Rows[i]["ItemCode"].ToString(), CmbTransType.Text, "", "");
                            if (DT2.Rows.Count > 0)
                            {
                                invoiceRateNew = DT2.Rows[0]["WeightQty"].ToString();
                                invoicerate1 = Convert.ToDouble(invoiceRateNew);
                            }
                        }
                        if (e > 0)
                        {
                            GrdScrapApp[GrdScrapApp.Rows.Count - 1, 7] = e;
                        }
                        else
                        {
                            GrdScrapApp[GrdScrapApp.Rows.Count - 1, 7] = invoicerate1;
                        }
                        string f = SW.SWGet_Name("Rate", "Tbl_BomCost", "ItemCode", DT.Rows[i]["ItemCode"].ToString());
                        double g = 0.0;
                        double g1 = 0.0;
                        double totalvalue = 0.0;
                        if (f != "" && f != null)
                        {
                            g = Convert.ToDouble(f);
                        }
                        GrdScrapApp[GrdScrapApp.Rows.Count - 1, 8] = g;
                        string m = DT.Rows[i]["ScrapQty"].ToString();
                        if (m != "" && m != null)
                        {
                            g1 = Convert.ToDouble(m);
                        }
                        double k = g1 * g;

                        GrdScrapApp[GrdScrapApp.Rows.Count - 1, 9] = Math.Round(k);
                        double a1 = Convert.ToDouble(DT.Rows[i]["ScrapQty"].ToString());
                        //double b1 = Convert.ToDouble(SW.SWGet_Name("WeightQty", "Tbl_ItemHd", "ItemCode", DT.Rows[i]["ItemCode"].ToString()));
                        double d1 = 0.0;
                        if (e > 0)
                        {
                            d1 = a1 * e;
                        }
                        else
                        {
                            d1 = a1 * invoicerate1;
                        }
                        //if (d1 > 0)
                        //{
                        GrdScrapApp[GrdScrapApp.Rows.Count - 1, 10] = SW.STRndFormatNo(d1, 4);
                        //}
                        //else
                        //{
                        //    GrdScrapApp[GrdScrapApp.Rows.Count - 1, 10] = invoicerate1;
                        //}
                        //if (e > 0)
                        //{
                        //GrdScrapApp[GrdScrapApp.Rows.Count - 1, 10] = e;
                        //}
                        //else
                        //{
                        //GrdScrapApp[GrdScrapApp.Rows.Count - 1, 10] = invoicerate1;
                        //}
                        GrdScrapApp[GrdScrapApp.Rows.Count - 1, 11] = invoiceRate;
                        double invoiceRate1 = Convert.ToDouble(invoiceRate);
                        double d2 = d1 * invoiceRate1;
                        GrdScrapApp[GrdScrapApp.Rows.Count - 1, 12] = SW.STRndFormatNo(d2, 2);
                        //GrdScrapApp[GrdScrapApp.Rows.Count - 1, 13] = DT.Rows[i]["OperationCode"].ToString();
                        //GrdScrapApp[GrdScrapApp.Rows.Count - 1, 14] = DT.Rows[i]["OperationName"].ToString();
                        if (k >= d2)
                        {
                            totalvalue = k - d2;
                        }
                        else if (d2 >= k)
                        {
                            totalvalue = d2 - k;
                        }
                        GrdScrapApp[GrdScrapApp.Rows.Count - 1, 15] = Math.Round(totalvalue);

                        GrdScrapApp[GrdScrapApp.Rows.Count - 1, 16] = Convert.ToString(DT.Rows[i]["ReasonName"].ToString());
                        GrdScrapApp[GrdScrapApp.Rows.Count - 1, 17] = Convert.ToDouble(DT.Rows[i]["Qty"].ToString());
                        GrdScrapApp[GrdScrapApp.Rows.Count - 1, 19] = DT.Rows[i]["JobCardNo"].ToString();
                        GrdScrapApp[GrdScrapApp.Rows.Count - 1, 20] = DT.Rows[i]["Type"].ToString();
                  
                        Reason = DT.Rows[i]["EntryNo"].ToString();

                        GrdScrapApp.Cols[18].DataType = System.Type.GetType("System.Boolean");
                        GrdScrapApp.Cols[18].AllowEditing = true;

                        GrdScrapApp.Cols[7].AllowEditing = true;
                        GrdScrapApp.Cols[8].AllowEditing = true;
                        GrdScrapApp.Cols[10].AllowEditing = true;
                        GrdScrapApp.Cols[11].AllowEditing = true;
                        GrdScrapApp.AutoSizeCols();
                    //}
                    //else
                    //{
                    //    Reason = DT.Rows[i]["EntryNo"].ToString();
                    //    GrdScrapApp[GrdScrapApp.Rows.Count - 1, 16] = Convert.ToString(DT.Rows[i]["ReasonName"].ToString());
                    //    GrdScrapApp[GrdScrapApp.Rows.Count - 1, 17] = Convert.ToDouble(DT.Rows[i]["Qty"].ToString());
                    //    GrdScrapApp[GrdScrapApp.Rows.Count - 1, 19] = DT.Rows[i]["JobCardNo"].ToString();
                    //    GrdScrapApp[GrdScrapApp.Rows.Count - 1, 20] = DT.Rows[i]["Type"].ToString();
                    //    GrdScrapApp.Cols[18].DataType = System.Type.GetType("System.Boolean");        
                    //    GrdScrapApp.Cols[18].AllowEditing = true;

                    //    GrdScrapApp.Cols[7].AllowEditing = true;
                    //    GrdScrapApp.Cols[8].AllowEditing = true;
                    //    GrdScrapApp.Cols[10].AllowEditing = true;
                    //    GrdScrapApp.Cols[11].AllowEditing = true;
                    //    GrdScrapApp.AutoSizeCols();
                    //}
                }
               

                GrdScrapApp.Subtotal(AggregateEnum.Sum, 0, -1, 6, "Total Qty");
                GrdScrapApp.Subtotal(AggregateEnum.Sum, 0, -1, 7, "Total Qty");
                GrdScrapApp.Subtotal(AggregateEnum.Sum, 0, -1, 8, "Total Qty");
                GrdScrapApp.Subtotal(AggregateEnum.Sum, 0, -1, 9, "Total Qty");
                GrdScrapApp.Subtotal(AggregateEnum.Sum, 0, -1, 10, "Total Qty");
                GrdScrapApp.Subtotal(AggregateEnum.Sum, 0, -1, 11, "Total Qty");
                GrdScrapApp.Subtotal(AggregateEnum.Sum, 0, -1, 12, "Total Qty");
                GrdScrapApp.Subtotal(AggregateEnum.Sum, 0, -1, 15, "Total Qty");
                GrdScrapApp.Subtotal(AggregateEnum.Sum, 0, -1, 17, "Total Qty");
         
                //SW.SWRowHeaderNocomp(GrdScrapApp);
            }
        }

        private void BtnGet_Click(object sender, EventArgs e)
        {
            try
            {
                if (TxtlocationCode.Text == "")
                {
                    MessageBox.Show("Location Code should not be empty");
                    return;
                }
                //CodeGen();
                DisplayLock();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

            //GrdScrapApp.Rows.Count = 2;
            //GrdScrapApp.Rows.Fixed = 2;
            //GrdScrapApp.Cols.Count = 18;

            //GrdScrapApp.AllowMerging = AllowMergingEnum.RestrictCols;
            //GrdScrapApp.AllowDragging = AllowDraggingEnum.Both;
            //GrdScrapApp.AllowFreezing = AllowFreezingEnum.Both;

            //GrdScrapApp.Rows[0].AllowMerging = true;
            //GrdScrapApp.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

            //for (int i = 0; i < 9; i++)
            //{
            //    GrdScrapApp[0, i] = "ITEM DETAILS";
            //}
            //GrdScrapApp[0, 9] = "SCRAP DETAILS";
            //GrdScrapApp[0, 10] = "SCRAP DETAILS";
            //GrdScrapApp[0, 11] = "SCRAP DETAILS";
            //GrdScrapApp[0, 12] = "SCRAP DETAILS";
            //GrdScrapApp[0, 13] = "SCRAP DETAILS";

            //GrdScrapApp.Cols[0].StyleNew.BackColor = Color.LemonChiffon;
            //GrdScrapApp.Cols[1].StyleNew.BackColor = Color.LemonChiffon;
            //GrdScrapApp.Cols[2].StyleNew.BackColor = Color.LemonChiffon;
            //GrdScrapApp.Cols[3].StyleNew.BackColor = Color.LemonChiffon;
            //GrdScrapApp.Cols[4].StyleNew.BackColor = Color.LemonChiffon;
            //GrdScrapApp.Cols[5].StyleNew.BackColor = Color.LemonChiffon;
            //GrdScrapApp.Cols[6].StyleNew.BackColor = Color.LemonChiffon;
            //GrdScrapApp.Cols[7].StyleNew.BackColor = Color.LemonChiffon;
            //GrdScrapApp.Cols[8].StyleNew.BackColor = Color.LemonChiffon;

            //GrdScrapApp.Cols[9].StyleNew.BackColor = Color.LightBlue;
            //GrdScrapApp.Cols[10].StyleNew.BackColor = Color.LightBlue;
            //GrdScrapApp.Cols[11].StyleNew.BackColor = Color.LightBlue;
            //GrdScrapApp.Cols[12].StyleNew.BackColor = Color.LightBlue;
            //GrdScrapApp.Cols[13].StyleNew.BackColor = Color.LightBlue;

            //GrdScrapApp.Cols[14].StyleNew.BackColor = Color.Lavender;
            //GrdScrapApp.Cols[15].StyleNew.BackColor = Color.Lavender;
            //GrdScrapApp.Cols[16].StyleNew.BackColor = Color.Lavender;
            //GrdScrapApp.Cols[17].StyleNew.BackColor = Color.Lavender;

            //GrdScrapApp[1, 0] = "Entry No";
            //GrdScrapApp[1, 1] = "Entry Date";
            //GrdScrapApp[1, 2] = "Item Code";
            //GrdScrapApp[1, 3] = "Item Name";
            //GrdScrapApp[1, 4] = "Customer Part No";
            //GrdScrapApp[1, 5] = "Scrap Qty";
            //GrdScrapApp[1, 6] = "Unit Weight";
            //GrdScrapApp[1, 7] = "Unit Price";
            //GrdScrapApp[1, 8] = "Total Value";
            //GrdScrapApp[1, 9] = "Scrap Weight";
            //GrdScrapApp[1, 10] = "Unit Price";
            //GrdScrapApp[1, 11] = "Total Scrap Value";
            //GrdScrapApp[1, 12] = "Scrap Item Code";
            //GrdScrapApp[1, 13] = "Scrap Item Name";
            //GrdScrapApp[1, 14] = "Total Loss";
            //GrdScrapApp[1, 15] = "Scrap Reason";
            //GrdScrapApp[1, 16] = "Transaction Type";
            //GrdScrapApp[1, 17] = "Approval";

            //GrdScrapApp.Rows.Count = 2;
            //DataTable DT = BL.ScrapAppSelect("Process", "", TxtlocationCode.Text, CmbTransType.Text);
            //if (DT.Rows.Count > 0)
            //{
            //    for (int i = 0; i < DT.Rows.Count; i++)
            //    {
            //        GrdScrapApp.Rows.Add();
            //        GrdScrapApp[GrdScrapApp.Rows.Count - 1, 0] = DT.Rows[i]["EntryNo"].ToString();
            //        GrdScrapApp[GrdScrapApp.Rows.Count - 1, 1] = Convert.ToDateTime(DT.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
            //        GrdScrapApp[GrdScrapApp.Rows.Count - 1, 2] = DT.Rows[i]["ItemCode"].ToString();
            //        GrdScrapApp[GrdScrapApp.Rows.Count - 1, 3] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DT.Rows[i]["ItemCode"].ToString());
            //        GrdScrapApp[GrdScrapApp.Rows.Count - 1, 4] = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", DT.Rows[i]["ItemCode"].ToString());
            //        GrdScrapApp[GrdScrapApp.Rows.Count - 1, 5] = DT.Rows[i]["ScrapQty"].ToString();
            //        GrdScrapApp[GrdScrapApp.Rows.Count - 1, 6] = "0.00";
            //        GrdScrapApp[GrdScrapApp.Rows.Count - 1, 7] = "0.00";
            //        GrdScrapApp[GrdScrapApp.Rows.Count - 1, 8] = "0.00";
            //        GrdScrapApp[GrdScrapApp.Rows.Count - 1, 9] = "0.00";
            //        GrdScrapApp[GrdScrapApp.Rows.Count - 1, 10] = "0.00";
            //        GrdScrapApp[GrdScrapApp.Rows.Count - 1, 11] = "0.00";
            //        GrdScrapApp[GrdScrapApp.Rows.Count - 1, 12] = "";
            //        GrdScrapApp[GrdScrapApp.Rows.Count - 1, 13] = "";
            //        GrdScrapApp[GrdScrapApp.Rows.Count - 1, 14] = "0.00";
            //        GrdScrapApp[GrdScrapApp.Rows.Count - 1, 15] = "";
            //        GrdScrapApp[GrdScrapApp.Rows.Count - 1, 16] = DT.Rows[i]["Flag"].ToString();
            //        GrdScrapApp.Cols[17].DataType = System.Type.GetType("System.Boolean");
            //        GrdScrapApp.Cols[17].AllowEditing = true;
            //        GrdScrapApp.AutoSizeCols();
            //    }
            //    //SW.SWRowHeaderNocomp(GrdScrapApp);
            //}

        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            GrdScrapApp.Rows.Count = 1;
            //DisplayLock();
            TxtlocationCode.Clear();
            TxtLocationName.Clear();
            TxtEntryNo.Clear(); 
            TxtAccYear.Clear();
            TxtEntryDate.Clear();
            CmbTransType.Text = "";
            //TxtPrepBy.Clear();

        }


        public void Callsearch(string _strOpt)
        {
            try
            {
                int CurrentRow = GrdScrapApp.Row;
                switch (_strOpt)
                {   
                    case "Location":
                        SW.SWComSearch("SELECT LocationCode,LocationName FROM Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "PreparedBy":
                        SW.SWComSearch("select DISTINCT EmployeeCode,EmployeeName from Tbl_EmployeeMaster", "PreparedBy", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "ScrapItemCode":


                        string JobcardType="";
                        //for (int i = 0; i < GrdScrapApp.Rows.Count - 2; i++)
                        //{

                        //    String Approved = Convert.ToString(GrdScrapApp[i + 2, 18]);
                        //    String ChkApproved;
                        //    if (Approved == "True")
                        //    {
                        //        JobcardType = SW.SWGet_Name("JobCardType", "Tbl_JobCard", "JobCardNo", Convert.ToString(GrdScrapApp[i + 2, 19]));
                        //    }
                        //}
                        JobcardType = SW.SWGet_Name("JobCardType", "ViwJobCard", "SubAssJobCardNo", Convert.ToString(GrdScrapApp[CurrentRow, 19]));
                        if (JobcardType == "Manufacturing")
                        {

                            SW.SWComSearch("select distinct ItemCode,ItemName from tbl_itemhd where Category='Scrap'", "ScrapItemCode", "ItemCode", "ItemName", this, "where", "Scrap Item Code", "Scrap Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("select distinct ItemCode,ItemName from tbl_itemhd where 1=1 and MainGroup='FG'", "ScrapItemCode", "ItemCode", "ItemName", this, "where", "Scrap Item Code", "Scrap Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                           
                        break;
                    case "EntryNoEdit":
                        SW.SWComSearch("select distinct EntryNo,EntryDate from Tbl_ScrapAppHd where 1=1", "EntryNoEdit", "EntryNo", "EntryDate", this, "where", "Entry No", "Entry Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;


                }
            }
            catch (Exception ex)
            {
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
                        TxtlocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        break;
                    case "PreparedBy":
                        TxtPrepBy.Text = FrmView.ListSubVar;
                        break;

                    case "ScrapItemCode":
                         int selectedRow = GrdScrapApp.Row;
                         //if (SW.SWFlexGridCheckReaptedTwo(GrdScrapApp, FrmView.listvar, FrmView.ListSubVar, 13, 14))
                         //{

                         GrdScrapApp[GrdScrapApp.Row , 13] = FrmView.listvar;
                         GrdScrapApp[GrdScrapApp.Row , 14] = FrmView.ListSubVar;

                         //GrdScrapApp[selectedRow, 13] = FrmView.listvar;
                         //GrdScrapApp[selectedRow, 14] = FrmView.ListSubVar;
                         //}
                        break;
                    case "EntryNoEdit":
                        TxtSProduct.Text = FrmView.listvar;
                       
                        break;


                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

         private void TxtLocationName_DoubleClick(object sender, EventArgs e)
         {
             try
             {
                 Callsearch("Location");
                 SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScrapApp");
                 FrmV.Show(this);
             }
             catch (Exception ex)
             {
                 MessageBox.Show(ex.Message.ToString());
             }
         }

         private void TxtLocationName_KeyDown(object sender, KeyEventArgs e)
         {
             if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
             {
                 int keyCode = (int)Keys.F1;
                 if ((int)e.KeyCode == keyCode)
                 {
                     Callsearch("Location");
                     SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScrapApp");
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

         private void TxtLocationName_KeyPress(object sender, KeyPressEventArgs e)
         {
             if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
             {
                 Callsearch("Location");
                 SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScrapApp");
                 FrmV.ShowDialog(this);
                 e.Handled = true;
             }
             e.Handled = true;    
         }

         private void TxtLocationName_Leave(object sender, EventArgs e)
         {
             lblhelp.Visible = false;
         }

         private void TxtLocationName_Enter(object sender, EventArgs e)
         {
             lblhelp.Visible = true;
         }

         private void TxtvendorName_DoubleClick(object sender, EventArgs e)
         {
             try
             {
                 Callsearch("Vendor");
                 SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScrapApp");
                 FrmV.Show(this);
             }
             catch (Exception ex)
             {
                 MessageBox.Show(ex.Message.ToString());
             }
         }

         private void TxtvendorName_Enter(object sender, EventArgs e)
         {
             //lblhelp1.Visible = true;
         }

         private void TxtvendorName_KeyDown(object sender, KeyEventArgs e)
         {
             if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
             {
                 int keyCode = (int)Keys.F1;
                 if ((int)e.KeyCode == keyCode)
                 {
                     Callsearch("Vendor");
                     SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScrapApp");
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

         private void TxtvendorName_KeyPress(object sender, KeyPressEventArgs e)
         {
             if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
             {
                 Callsearch("Vendor");
                 SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScrapApp");
                 FrmV.ShowDialog(this);
                 e.Handled = true;
             }
             e.Handled = true;   
         }

         private void TxtvendorName_Leave(object sender, EventArgs e)
         {
             //lblhelp1.Visible = false;
         }

         private void TxtlocationCode_DoubleClick(object sender, EventArgs e)
         {
             try
             {
                 if (BtnSubmit.Text == "&Submit")
                 {
                     Callsearch("Location");
                     SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScrapApp");
                     FrmV.Show(this);
                 }
             }
             catch (Exception ex)
             {
                 MessageBox.Show(ex.Message.ToString());
             }
         }

         private void TxtlocationCode_Enter(object sender, EventArgs e)
         {
             lblhelp.Visible = true;
         }

         private void TxtlocationCode_Leave(object sender, EventArgs e)
         {
             lblhelp.Visible = false;
         }

         private void TxtlocationCode_KeyDown(object sender, KeyEventArgs e)
         {
             try
             {
                 if (BtnSubmit.Text == "&Submit")
                 {
                     int keyCode = (int)Keys.F1;
                     if ((int)e.KeyCode == keyCode)
                     {
                         Callsearch("Location");
                         SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScrapApp");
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

         private void TxtlocationCode_KeyPress(object sender, KeyPressEventArgs e)
         {
             try
             {
                 if (BtnSubmit.Text == "&Submit")
                 {
                     if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                     {
                         Callsearch("Location");
                         SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScrapApp");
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

         private void TxtPrepBy_DoubleClick(object sender, EventArgs e)
         {
             //try
             //{
             //    if (BtnSubmit.Text == "&Submit")
             //    {
             //        Callsearch("PreparedBy");
             //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScrapApp");
             //        FrmV.Show(this);
             //    }
             //}
             //catch (Exception ex)
             //{
             //    MessageBox.Show(ex.Message.ToString());
             //}
         }

         private void TxtPrepBy_Enter(object sender, EventArgs e)
         {
         //    lblhelp2.Visible = true;
         }

         private void TxtPrepBy_Leave(object sender, EventArgs e)
         {
             //lblhelp2.Visible = false;
         }

         private void TxtPrepBy_KeyDown(object sender, KeyEventArgs e)
         {
             //try
             //{
             //    if (BtnSubmit.Text == "&Submit")
             //    {
             //        int keyCode = (int)Keys.F1;
             //        if ((int)e.KeyCode == keyCode)
             //        {
             //            Callsearch("PreparedBy");
             //            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScrapApp");
             //            FrmV.Show(this);
             //        }
             //        else
             //        {
             //            e.SuppressKeyPress = false;
             //        }
             //    }
             //}
             //catch (Exception ex)
             //{
             //    MessageBox.Show(ex.Message.ToString());
             //}
         }

         private void TxtPrepBy_KeyPress(object sender, KeyPressEventArgs e)
         {
             //try
             //{
             //    if (BtnSubmit.Text == "&Submit")
             //    {
             //        if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
             //        {
             //            Callsearch("PreparedBy");
             //            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScrapApp");
             //            FrmV.Show(this);
             //            e.Handled = true;
             //        }
             //    }
             //}
             //catch (Exception ex)
             //{
             //    MessageBox.Show(ex.Message.ToString());
             //}
         }

         private void DTP1_ValueChanged(object sender, EventArgs e)
         {
             try
             {
                 TxtEntryDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
             }
             catch (Exception ex)
             {
                 MessageBox.Show(ex.Message.ToString());
             }
         }

         private void TxtlocationCode_TextChanged(object sender, EventArgs e)
         {
             try
             {
                 CodeGen();
                 //DisplayLock();
             }
             catch (Exception ex)
             {
                 MessageBox.Show(ex.Message.ToString());
             }
         }

         private void FrmScrapApp_Load(object sender, EventArgs e)
         {
             SW.SetFunctionalrights("Quality", "Scrap Approval");
             SW.SWFormButtonStatus(this, StrAction);
             SW.SWRowHeaderNocomp(GrdSSuppEnq);
             //CmbType.SelectedIndex = 0;
             //DisplayLock();
             TxtPrepBy.Text = MdlAuto.StrUserName;
             //FillGrid();
         }

         private void BtnReport_Click(object sender, EventArgs e)
         {
             DataTable DtInsert = new DataTable();
             DataTable DtData = new DataTable();
             DataTable DtAllocate = new DataTable();
             DataRow DRow = null;

             string EntryNo = TxtlocationCode.Text + TxtEntryNo.Text + '/' + TxtAccYear.Text;

             DtData.Columns.Add(new DataColumn("EntryNo", typeof(string)));
             DtData.Columns.Add(new DataColumn("TransNo", typeof(string)));
             DtData.Columns.Add(new DataColumn("TransDate", typeof(string)));
             DtData.Columns.Add(new DataColumn("ItemCode", typeof(string)));
             DtData.Columns.Add(new DataColumn("ScrapQty", typeof(double)));
             DtData.Columns.Add(new DataColumn("UnitWeight", typeof(double)));
             DtData.Columns.Add(new DataColumn("UnitPrice", typeof(double)));
             DtData.Columns.Add(new DataColumn("TotalValue", typeof(double)));
             DtData.Columns.Add(new DataColumn("ScrapWeight", typeof(double)));
             DtData.Columns.Add(new DataColumn("ScrapUnitPrice", typeof(double)));
             DtData.Columns.Add(new DataColumn("TotalScrapValue", typeof(double)));
             DtData.Columns.Add(new DataColumn("ScrapItemCode", typeof(string)));
             DtData.Columns.Add(new DataColumn("ScrapItemName", typeof(string)));
             DtData.Columns.Add(new DataColumn("TotalLoss", typeof(double)));
             DtData.Columns.Add(new DataColumn("ScrapReason", typeof(string)));
             DtData.Columns.Add(new DataColumn("Approval", typeof(string)));

             DtData.Columns.Add(new DataColumn("Qty", typeof(double)));
             DtData.Columns.Add(new DataColumn("JobCardNo", typeof(string)));
             DtData.Columns.Add(new DataColumn("Type", typeof(string)));
             DtData.Columns.Add(new DataColumn("SINo", typeof(int)));

             for (int i = 0; i < GrdScrapApp.Rows.Count - 2; i++)
             {
                 DRow = DtData.NewRow();
                 String Approved = Convert.ToString(GrdScrapApp[i + 2, 18]);
                 String ChkApproved;
                 if (Approved == "True")
                 {
                     ChkApproved = "1";
                 }
                 else
                 {
                     ChkApproved = "0";
                 }
                
                 if (ChkApproved == "1")
                 {
                     DRow["EntryNo"] = EntryNo;
                     DRow["TransNo"] = Convert.ToString(GrdScrapApp[i + 2, 1]);
                     DRow["TransDate"] = Convert.ToString(GrdScrapApp[i + 2, 2]);
                     DRow["ItemCode"] = Convert.ToString(GrdScrapApp[i + 2, 3]);
                     DRow["ScrapQty"] = Convert.ToDouble(GrdScrapApp[i + 2, 6]);
                     DRow["UnitWeight"] = Convert.ToDouble(GrdScrapApp[i + 2, 7]);
                     DRow["UnitPrice"] = Convert.ToDouble(GrdScrapApp[i + 2, 8]);
                     DRow["TotalValue"] = Convert.ToDouble(GrdScrapApp[i + 2, 9]);
                     DRow["ScrapWeight"] = Convert.ToDouble(GrdScrapApp[i + 2, 10]);
                     DRow["ScrapUnitPrice"] = Convert.ToDouble(GrdScrapApp[i + 2, 11]);
                     DRow["TotalScrapValue"] = Convert.ToDouble(GrdScrapApp[i + 2, 12]);
                     DRow["ScrapItemCode"] = Convert.ToString(GrdScrapApp[i + 2, 13]);
                     DRow["ScrapItemName"] = Convert.ToString(GrdScrapApp[i + 2, 14]);
                     DRow["TotalLoss"] = Convert.ToDouble(GrdScrapApp[i + 2, 15]);
                     DRow["ScrapReason"] = Convert.ToString(GrdScrapApp[i + 2, 16]);
                     DRow["Qty"] = Convert.ToDouble(GrdScrapApp[i + 2, 17]);
                     DRow["JobCardNo"] = Convert.ToString(GrdScrapApp[i + 2, 19]);
                     DRow["Type"] = Convert.ToString(GrdScrapApp[i + 2, 20]);
                     DRow["Approval"] = ChkApproved;
                     DRow["SINo"] = Convert.ToInt32(i + 1);
                     DtData.Rows.Add(DRow);
                     DtAllocate = DtData;
                 }
                 DtInsert = BL.ScrapApp(EntryNo, TxtEntryDate.Text, TxtEntryNo.Text, TxtAccYear.Text, SWOT_MFG.MdlAuto.StrUserName,
                 (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), TxtPrepBy.Text, TxtlocationCode.Text, CmbTransType.Text, "Report", DtAllocate);
             }
             //FrmRptView frmrep = new FrmRptView("Reports\\ScrapApproval.rpt", ("({TmpScrapApproval.ItemCode} = '") + DtAllocate.Rows[0]["ItemCode"] + "')", "Bt", "", "", 0, "");
             FrmRptView frmrep = new FrmRptView("Reports\\ScrapApproval.rpt", "", "Bt", "", "", 0, "");
             frmrep.Show();
             frmrep.BringToFront();
         }

         private void GrdScrapApp_Click(object sender, EventArgs e)
         {
             //int currentrow = GrdScrapApp.Row;
             //if (GrdScrapApp.IsCellSelected(currentrow, 12))
             //{
             //    double a1 = Convert.ToDouble(GrdScrapApp[GrdScrapApp.Row, 10]);
             //    double b1 = Convert.ToDouble(GrdScrapApp[GrdScrapApp.Row, 11]);
             //    double d1 = a1 * b1;
             //    GrdScrapApp[currentrow, 9] = d1;
             //}
         }

         private void GrdScrapApp_MouseDoubleClick(object sender, MouseEventArgs e)
         {
             if (GrdScrapApp.MouseRow > 0 && GrdScrapApp.MouseCol > 0)
             {
                 if (GrdScrapApp.ColSel == 13)
                 {
                     int selectedRow = GrdScrapApp.Row;

                     //if (Convert.ToString(GrdScrapApp[selectedRow, 3]) != "")
                     //{

                         Callsearch("ScrapItemCode");
                         SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScrapApp");
                         FrmV.ShowDialog(this);
                     //}
                 }

             }
         }

         private void GrdScrapApp_KeyDown(object sender, KeyEventArgs e)
         {
             int selectedRow = GrdScrapApp.Row;
             int keyCode = (int)Keys.F1;
             if (e.KeyCode == Keys.Enter)
             {
                 e.SuppressKeyPress = true;
                 SW.SWFlexLastColRowGen(GrdScrapApp, GrdScrapApp.Cols.Count, 13);
             }
             if ((int)e.KeyCode == keyCode)
             {
                 if (GrdScrapApp.ColSel == 13)
                 {
                     //if (ChkOpenPo.Checked == false)
                     {
                         Callsearch("ScrapItemCode");
                         SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScrapApp");
                         FrmV.ShowDialog(this);
                     }
                 }
             }
         }

         private void GrdScrapApp_KeyPress(object sender, KeyPressEventArgs e)
         {
             int selectedRows = GrdScrapApp.Row;
             if (GrdScrapApp.ColSel == 13)
             {
                 if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                 {
                     Callsearch("ScrapItemCode");
                     SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScrapApp");
                     FrmV.ShowDialog(this);
                 }
             }
         }

         private void GrdScrapApp_AfterEdit(object sender, RowColEventArgs e)
         {
             int currentrow = GrdScrapApp.Row;
             if (GrdScrapApp.IsCellSelected(currentrow, 12))
             {
                 double a1 = Convert.ToDouble(GrdScrapApp[currentrow, 10]);
                 double b1 = Convert.ToDouble(GrdScrapApp[currentrow, 11]);
                 double d1 = a1 * b1;
                 GrdScrapApp[currentrow, 12] = d1;
             }
             if (GrdScrapApp.IsCellSelected(currentrow, 9))
             {
                 double cc1 = Convert.ToDouble(GrdScrapApp[currentrow, 7]);
                 double de1 = Convert.ToDouble(GrdScrapApp[currentrow, 8]);
                 double dd1 = cc1 * de1;
                 GrdScrapApp[currentrow, 9] = dd1;
             }
             if (GrdScrapApp.IsCellSelected(currentrow, 15))
             {
                 double a1 = Convert.ToDouble(GrdScrapApp[currentrow, 9]);
                 double b1 = Convert.ToDouble(GrdScrapApp[currentrow, 12]);
                 double d1 = 0.00;
                 if (a1 >= b1)
                 {
                     d1 = a1 - b1;
                 }
                 else if (b1 >= a1)
                 {
                     d1 = b1 - a1;
                 }
                 GrdScrapApp[currentrow, 15] = d1;
             }
         }

         private void GrdScrapApp_SetupEditor(object sender, RowColEventArgs e)
         {
             GrdScrapApp.Cols[6].Editor = this.textBox1;
             GrdScrapApp.Cols[7].Editor = this.textBox2;
             GrdScrapApp.Cols[8].Editor = this.textBox3;
             GrdScrapApp.Cols[9].Editor = this.textBox4;
             GrdScrapApp.Cols[10].Editor = this.textBox5;
             GrdScrapApp.Cols[11].Editor = this.textBox6;
             GrdScrapApp.Cols[12].Editor = this.textBox7;
             GrdScrapApp.Cols[15].Editor = this.textBox8;
             this.textBox1.ReadOnly = false;
             this.textBox2.ReadOnly = false;
             this.textBox3.ReadOnly = false;
             this.textBox4.ReadOnly = false;
             this.textBox5.ReadOnly = false;
             this.textBox6.ReadOnly = false;
             this.textBox7.ReadOnly = false;
             this.textBox8.ReadOnly = false;
         }

         private void textBox1_Validated(object sender, EventArgs e)
         {
             
         }

         private void textBox1_KeyPress(object sender, KeyPressEventArgs e)
         {
             SW1.FlexAllowNumeric(textBox1, e);
         }

         private void textBox3_KeyPress(object sender, KeyPressEventArgs e)
         {
             SW1.FlexAllowNumeric(textBox3, e);
         }

         private void textBox2_KeyPress(object sender, KeyPressEventArgs e)
         {
             SW1.FlexAllowNumeric(textBox2, e);
         }

         private void textBox4_KeyPress(object sender, KeyPressEventArgs e)
         {
             SW1.FlexAllowNumeric(textBox4, e);
         }

         private void textBox5_KeyPress(object sender, KeyPressEventArgs e)
         {
             SW1.FlexAllowNumeric(textBox5, e);
         }

         private void textBox6_KeyPress(object sender, KeyPressEventArgs e)
         {
             SW1.FlexAllowNumeric(textBox6, e);
         }

         private void textBox7_KeyPress(object sender, KeyPressEventArgs e)
         {
             SW1.FlexAllowNumeric(textBox7, e);
         }

         private void textBox8_KeyPress(object sender, KeyPressEventArgs e)
         {
             SW1.FlexAllowNumeric(textBox8, e);
         }

         private void TxtSProduct_DoubleClick(object sender, EventArgs e)
         {
             
                 Callsearch("EntryNoEdit");
                 SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScrapApp");
                 FrmV.Show(this);
             
         }

         private void TxtSProduct_TextChanged(object sender, EventArgs e)
         {
             if (TxtSProduct.Text != "")
             {
                 DataTable dt = new DataTable();
                 dt = BL.ScrapAppSelect("TextChange", TxtSProduct.Text, "", "", "", "", "");

                 int row = dt.Rows.Count;
                 if (row > 0)
                 {
                     GrdSSuppEnq.DataSource = dt;
                     SW.SWRowHeaderNocomp(GrdSSuppEnq);
                 }
                 /*GrdSSuppEnq.Rows.Count = 1;
                 for (int i = 0; i < dt.Rows.Count; i++)
                 {
                     GrdSSuppEnq.Rows.Add();
                     //GrdSSuppEnq[i + 1, 0] = dt.Rows[i]["RowNumber"].ToString();
                     GrdSSuppEnq[i + 1, 1] = dt.Rows[i]["EntryNo"].ToString();
                     GrdSSuppEnq[i + 1, 2] = Convert.ToDateTime(dt.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                     GrdSSuppEnq[i + 1, 3] = dt.Rows[i]["ItemCode"].ToString();
                     GrdSSuppEnq[i + 1, 4] = SW.SWGet_Name("ItemName", "Tbl_itemhd", "Itemcode", dt.Rows[i]["ItemCode"].ToString());
                     GrdSSuppEnq[i + 1, 5] = dt.Rows[i]["ScrapItemCode"].ToString();
                     GrdSSuppEnq[i + 1, 6] = dt.Rows[i]["ScrapItemName"].ToString();

                 }*/
             }
         }
         public void DisplayHeaderTable(String InvoiceNo)
         {
             try
             {
                 DataTable DS = new DataTable();
                 DS = BL.ScrapAppSelect("SelectHd", InvoiceNo, "", "", "", "", "");
                 if (DS.Rows.Count > 0)
                 {
                     TxtlocationCode.Text = DS.Rows[0]["LocationCode"].ToString();
                     TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", DS.Rows[0]["LocationCode"].ToString());
                     CmbTransType.Text = DS.Rows[0]["TransType"].ToString();
                     TxtEntryNo.Text = DS.Rows[0]["EntryNo"].ToString();
                     TxtAccYear.Text = DS.Rows[0]["AccYear"].ToString();
                     TxtEntryDate.Text = DS.Rows[0]["EntryDate"].ToString();
                     TxtPrepBy.Text = DS.Rows[0]["PreparedBy"].ToString();
                    
                 }
             }
             catch (Exception ex)
             {
                 MessageBox.Show(ex.Message.ToString());
             }
         }

         public void DisplayDtTable(String InvoiceNo)
         {
             try
             {
                 GrdScrapApp.Rows.Count = 2;
                 GrdScrapApp.Rows.Fixed = 2;
                 GrdScrapApp.Cols.Count = 21;

                 GrdScrapApp.AllowMerging = AllowMergingEnum.RestrictCols;
                 GrdScrapApp.AllowDragging = AllowDraggingEnum.Both;
                 GrdScrapApp.AllowFreezing = AllowFreezingEnum.Both;

                 GrdScrapApp.Rows[0].AllowMerging = true;
                 GrdScrapApp.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

                 for (int i = 0; i < 9; i++)
                 {
                     GrdScrapApp[0, i] = "ITEM DETAILS";
                 }
                 GrdScrapApp[0, 10] = "SCRAP DETAILS";
                 GrdScrapApp[0, 11] = "SCRAP DETAILS";
                 GrdScrapApp[0, 12] = "SCRAP DETAILS";
                 GrdScrapApp[0, 13] = "SCRAP DETAILS";
                 GrdScrapApp[0, 14] = "SCRAP DETAILS";

                 GrdScrapApp.Cols[0].StyleNew.BackColor = Color.Lavender;
                 GrdScrapApp.Cols[1].StyleNew.BackColor = Color.LemonChiffon;
                 GrdScrapApp.Cols[2].StyleNew.BackColor = Color.LemonChiffon;

                 GrdScrapApp.Cols[3].StyleNew.BackColor = Color.LemonChiffon;
                 GrdScrapApp.Cols[4].StyleNew.BackColor = Color.LemonChiffon;
                 GrdScrapApp.Cols[5].StyleNew.BackColor = Color.LemonChiffon;
                 GrdScrapApp.Cols[6].StyleNew.BackColor = Color.LemonChiffon;
                 GrdScrapApp.Cols[7].StyleNew.BackColor = Color.LemonChiffon;
                 GrdScrapApp.Cols[8].StyleNew.BackColor = Color.LemonChiffon;
                 GrdScrapApp.Cols[9].StyleNew.BackColor = Color.LemonChiffon;

                 GrdScrapApp.Cols[10].StyleNew.BackColor = Color.LightBlue;
                 GrdScrapApp.Cols[11].StyleNew.BackColor = Color.LightBlue;
                 GrdScrapApp.Cols[12].StyleNew.BackColor = Color.LightBlue;
                 GrdScrapApp.Cols[13].StyleNew.BackColor = Color.LightBlue;
                 GrdScrapApp.Cols[14].StyleNew.BackColor = Color.LightBlue;

                 GrdScrapApp.Cols[15].StyleNew.BackColor = Color.Lavender;
                 GrdScrapApp.Cols[16].StyleNew.BackColor = Color.Lavender;
                 GrdScrapApp.Cols[17].StyleNew.BackColor = Color.Lavender;
                 GrdScrapApp.Cols[13].AllowEditing = false;
                 GrdScrapApp.Cols[7].AllowEditing = true;
                 GrdScrapApp.Cols[8].AllowEditing = true;
                 GrdScrapApp.Cols[10].AllowEditing = true;
                 GrdScrapApp.Cols[11].AllowEditing = true;

                 GrdScrapApp[1, 0] = "Transaction Type";
                 GrdScrapApp[1, 1] = "Entry No";
                 GrdScrapApp[1, 2] = "Entry Date";
                 GrdScrapApp[1, 3] = "Item Code";
                 GrdScrapApp[1, 4] = "Item Name";
                 GrdScrapApp[1, 5] = "Customer Part No";
                 GrdScrapApp[1, 6] = "Scrap Qty";
                 GrdScrapApp[1, 7] = "Unit Weight";
                 GrdScrapApp[1, 8] = "Unit Price";
                 GrdScrapApp[1, 9] = "Total Value";
                 GrdScrapApp[1, 10] = "Scrap Weight";
                 GrdScrapApp[1, 11] = "Unit Price";
                 GrdScrapApp[1, 12] = "Total Scrap Value";
                 GrdScrapApp[1, 13] = "Scrap Item Code";
                 GrdScrapApp[1, 14] = "Scrap Item Name";
                 GrdScrapApp[1, 15] = "Total Loss";
                 GrdScrapApp[1, 16] = "Scrap Reason";
                 GrdScrapApp[1, 17] = "Qty";
                 GrdScrapApp[1, 18] = "Approval";
                 GrdScrapApp[1, 19] = "JobCardNo";
                 GrdScrapApp[1, 20] = "Type";

                 DataTable DS = new DataTable();
                // GrdScrapApp.Rows.Count = 1;
                 DS = BL.ScrapAppSelect("SelectDt", InvoiceNo, "", "", "", "", "");
                 int row = DS.Rows.Count;
                 if (row > 0)
                 {
                    
                     for (int i = 0; i < row; i++)
                     {
                         GrdScrapApp.Rows.Add();
                         GrdScrapApp[GrdScrapApp.Rows.Count - 1, 1] = DS.Rows[i]["TransNo"].ToString();

                         String DcDate;
                         DcDate = Convert.ToString(DS.Rows[i]["TransDate"].ToString());
                         if (DcDate.ToString() == "")
                         {
                             GrdScrapApp[GrdScrapApp.Rows.Count - 1, 2] = "";
                         }
                         else
                         {
                             GrdScrapApp[GrdScrapApp.Rows.Count - 1, 2] = Convert.ToDateTime(DcDate).ToString("dd/MM/yyyy");
                         }
                         GrdScrapApp[GrdScrapApp.Rows.Count - 1, 3] = DS.Rows[i]["ItemCode"].ToString();
                         GrdScrapApp[GrdScrapApp.Rows.Count - 1, 4] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DS.Rows[i]["ItemCode"].ToString());
                         GrdScrapApp[GrdScrapApp.Rows.Count - 1, 5] = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", DS.Rows[i]["ItemCode"].ToString());
                         GrdScrapApp[GrdScrapApp.Rows.Count - 1, 6] = DS.Rows[i]["ScrapQty"].ToString();

                         GrdScrapApp[GrdScrapApp.Rows.Count - 1, 7] = DS.Rows[i]["UnitWeight"].ToString();
                         GrdScrapApp[GrdScrapApp.Rows.Count - 1, 8] = DS.Rows[i]["UnitPrice"].ToString();
                         GrdScrapApp[GrdScrapApp.Rows.Count - 1, 9] = DS.Rows[i]["TotalValue"].ToString();
                         GrdScrapApp[GrdScrapApp.Rows.Count - 1, 10] = DS.Rows[i]["ScrapWeight"].ToString();
                         GrdScrapApp[GrdScrapApp.Rows.Count - 1, 11] = DS.Rows[i]["ScrapUnitPrice"].ToString();
                         GrdScrapApp[GrdScrapApp.Rows.Count - 1, 12] = DS.Rows[i]["TotalScrapValue"].ToString();
                         GrdScrapApp[GrdScrapApp.Rows.Count - 1, 13] = DS.Rows[i]["ScrapItemCode"].ToString();

                         GrdScrapApp[GrdScrapApp.Rows.Count - 1, 14] = DS.Rows[i]["ScrapItemName"].ToString();
                         GrdScrapApp[GrdScrapApp.Rows.Count - 1, 15] = DS.Rows[i]["TotalLoss"].ToString();
                         GrdScrapApp[GrdScrapApp.Rows.Count - 1, 16] = DS.Rows[i]["ScrapReason"].ToString();
                         GrdScrapApp[GrdScrapApp.Rows.Count - 1, 17] = DS.Rows[i]["Qty"].ToString();
                         GrdScrapApp[GrdScrapApp.Rows.Count - 1, 18] = DS.Rows[i]["Approval"].ToString();
                         GrdScrapApp[GrdScrapApp.Rows.Count - 1, 19] = DS.Rows[i]["JobCardNo"].ToString();
                         GrdScrapApp[GrdScrapApp.Rows.Count - 1, 20] = DS.Rows[i]["Type"].ToString();

                     }
                     SW.SWRowHeaderNocomp(GrdScrapApp);
                   
                 }
             }
             catch (Exception ex)
             {
                 MessageBox.Show(ex.Message.ToString());
             }
         }


         private void GrdSSuppEnq_Click(object sender, EventArgs e)
         {
            
         }

         private void GrdSSuppEnq_MouseClick(object sender, MouseEventArgs e)
         {
             int CurrentRow = GrdSSuppEnq.Row;

             if (GrdSSuppEnq.MouseRow > 0)
             {
                 if (CurrentRow >= 1)
                 {
                     if (Convert.ToString(GrdSSuppEnq[CurrentRow, 1]) != "")
                     {
                         if (GrdSSuppEnq.ColSel == 7)
                         {
                             // SW.SetFunctionalrights("Purchase", "Purchase Order GST");
                             StrAction = "Update";
                             BtnSubmit.Text = "&Update";
                             TxtEntryNo.Text = Convert.ToString(GrdSSuppEnq[CurrentRow, 1]);
                             DisplayHeaderTable(Convert.ToString(GrdSSuppEnq[CurrentRow, 1]));
                             DisplayDtTable(Convert.ToString(GrdSSuppEnq[CurrentRow, 1]));
                             TblControl.SelectedTab = Add;
                             //ChkWithSchedule.Enabled = true;
                             SW.SWFormButtonStatus(this, "Update");
                             GrdSSuppEnq.Col = 1;
                             FillGrid();
                         }

                     }
                 }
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
             if (GrdSSuppEnq.Rows.Count > 1)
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

         private void TxtPageNo_KeyPress(object sender, KeyPressEventArgs e)
         {
             SW.PageNoNumeric(TxtPageNo, e);
         }

         private void TxtPageNo_Validated(object sender, EventArgs e)
         {
             if (Convert.ToDouble(GrdSSuppEnq.Rows.Count) > 2)
             {
                 if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                 {
                     SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
                 }
             }

         }

         private void BtnGo_Click(object sender, EventArgs e)
         {
             if (GrdSSuppEnq.Rows.Count > 1)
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
              

         }


         private void CalculateTotalPages(int PageSize)
         {
             DataTable dt = new DataTable();
             dt = BL.ScrapAppSelect("FillGrid1", "", "", "", "", "", "");
             int rowCount = dt.Rows.Count;
             this.TotalPage = rowCount / PageSize;
             if (rowCount % PageSize > 0) // if remainder is more than  zero 
             {
                 this.TotalPage += 1;
             }
         }

         private void TblControl_SelectedIndexChanged(object sender, EventArgs e)
         {
             try
             {
                 if (TblControl.SelectedTab.Text == "Edit")
                 {
                   
                     SW.SWCntrlsClear(this);
                     
                     StrAction = "Cancel";
                     SW.SetFunctionalrights("Quality", "Sales Return Inspection");
                     SW.SWFormButtonStatus(this, "Cancel");
                     CodeGen();
                     CmbPageSize.SelectedIndex = 0;
                     this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                     Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                     //TxtPageNo.Text = "1";
                     FillGrid();
                 }
                 else
                 {
                     if (StrAction == "Cancel")
                     {
                         SW.SWCntrlsClear(this);
                         StrAction = "Save";
                         BtnSubmit.Text = "&Submit";
                         CodeGen();
                         GrdScrapApp.Rows.Count = 1;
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

         private void btnshowall_Click(object sender, EventArgs e)
         {
             FillGrid1();
             TxtSProduct.Clear();
         }

         private void TxtEntryDate_KeyPress(object sender, KeyPressEventArgs e)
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
                         SW.SWDate(keyascii, TxtEntryDate);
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
                 System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                 System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                 MessageBox.Show(ex.Message.ToString());
             } 
         }
    }
}