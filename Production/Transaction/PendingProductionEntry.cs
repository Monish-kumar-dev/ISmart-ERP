using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;

namespace SWOT_MFG
{
    public partial class PendingProductionEntry : Form
    {
        SWOTCommon SW = new SWOTCommon();
        SWOTCommonNew SW1 = new SWOTCommonNew();   
        Blayer BL = new Blayer();
        String StrAction, ErrorResult, TmpInc;
        String Itemcode;
        double GST1 = 0;
        int PndFlag = 1;
        int _intIncNo, _RevIncNo;
        String TmprevInc;
        private static string CostEstimationNo, RefWoNo = "";
        DataTable DtAllocate1 = new DataTable();
        DataTable DtData1 = new DataTable();
        DataRow DRow1;
        DataTable DtAllocate2 = new DataTable();
        DataTable DtData2 = new DataTable();
        DataRow DRow2;
        DataTable DtData = new DataTable();
        DataTable DtAllocate = new DataTable();
        DataRow DRow = null;
       bool isCalculating = false;

        public PendingProductionEntry()
        {
            InitializeComponent();
        }

        private void textBox1_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ProductionEntry");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PendingProductionEntry");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void textBox1_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ProductionEntry");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PendingProductionEntry");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void textBox1_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {

                        Callsearch("ProductionEntry");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PendingProductionEntry");
                        FrmV.Show(this);
                        e.Handled = true;
                    
                }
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

                    case "ProductionEntry":
                        //SW.SWComSearch("select distinct d.OpCode,e.OperationName from tbl_jobcard a inner join tbl_itemhd b on b.itemcode=a.itemcode inner join tbl_prdentjob c on c.jobcardno=a.jobcardno inner join tbl_flowprocessdt d on d.retitemcode=c.retitemcode and d.itemcode=c.partno and d.opno=c.opno inner join tbl_operation e on e.operationcode=d.opcode",// where d.OpCode='"+textBox1.Text+"'",
                        //"ProductionEntry", "d.OpCode", "e.OperationName", this, "", "Operation Code", "Operation Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        SW.SWComSearch("select distinct d.OpCode,e.OperationName from tbl_flowprocessdt d inner join tbl_operation e on e.operationcode=d.opcode where d.OpCode='pc' and d.Location='inhouse'",// where d.OpCode='"+textBox1.Text+"'",
                        "ProductionEntry", "d.OpCode", "e.OperationName", this, "", "Operation Code", "Operation Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                      break;
                    case "Location":
                        SW.SWComSearch("select Locationcode,locationname from tbl_location where 1=1",
                        "Location", "Locationcode", "Locationname", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "EntryNo":
                        SW.SWComSearch("select distinct b.ProductionNo,b.ProductionDate,a.JobCardNo from tbl_prdentjob a inner join tbl_prdenthd b on a.productionno=b.productionno",
                        "EntryNo", "b.ProductionNo", "b.ProductionDate", this, "", "Entry No", "Entry Date", "Desc", "a.JobCardNo", "JobCard No", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Machine":
                        //SW.SWComSearch("select distinct MachineCode, MachineName from tbl_machinehd where 1=1",
                        //"Machine", "MachineCode", "MachineName", this, "where", "Machine Code", "Machine Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        SW.SWComSearch("select distinct MachineCode, MachineName from Tbl_MachineHd a inner join tbl_location b on a.location=b.locationcode where  a.location = '" + textBox4.Text + "'  ",
                       "Machine", "MachineCode", "MachineName", this, "where", "Machine Code", "Machine Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                       
                        
                        break;
                    case "RejReason":
                        SW1.SWComSearch("USPS_ProductionCallsearch", "RejReason", "RejReason", "", "", "", "", "", "", "", "", "");
                        break;

                    case "RewReason":
                        SW1.SWComSearch("USPS_ProductionCallsearch", "RewReason", "RewReason", "", "", "", "", "", "", "", "", "");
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
                    case "ProductionEntry":
                       textBox1.Text=FrmView.listvar;
                       textBox2.Text = FrmView.ListSubVar;
                       ProductionEntry();
                      
                       break;
                    case "Location":
                        textBox4.Text = FrmView.listvar;
                        textBox3.Text = FrmView.ListSubVar;
                        CodeGen();
                        break;
                    case "EntryNo":
                        textBox10.Text = FrmView.listvar;
                        textBox9.Text = FrmView.ListSubVar;
                        break;
                    case "Machine":
                        textBox11.Text = FrmView.listvar;
                        textBox8.Text = FrmView.ListSubVar;
                        break;
                  
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    
                    case "RejReason":
                        int RowCount = GrdRej.RowCount;

                        if (SW.SWGridCheckReapted(GrdRej, FrmViewNew.listvar, 0))
                        {
                            GrdRej.Rows.Add();
                            RowCount = GrdRej.RowCount;
                            GrdRej.Rows[RowCount - 2].Cells[0].Value = FrmViewNew.listvar;
                            GrdRej.Rows[RowCount - 2].Cells[1].Value = FrmViewNew.ListSubVar;
                            GrdRej.Rows[RowCount - 2].Cells[2].Selected = true;
                            GrdRej.CurrentCell = GrdRej.Rows[RowCount - 2].Cells[2];
                        }
                        else
                        {
                            MessageBox.Show("Reason Already Exists", SW.strCompanyName);
                        }
                        break;

                    case "RewReason":
                        RowCount = GrdRw.RowCount;
                        if (SW.SWGridCheckReapted(GrdRw, FrmViewNew.listvar, 0))
                        {
                            GrdRw.Rows.Add();
                            RowCount = GrdRw.RowCount;
                            GrdRw.Rows[RowCount - 2].Cells[0].Value = FrmViewNew.listvar;
                            GrdRw.Rows[RowCount - 2].Cells[1].Value = FrmViewNew.ListSubVar;
                            GrdRw.Rows[RowCount - 2].Cells[2].Selected = true;
                            GrdRw.CurrentCell = GrdRw.Rows[RowCount - 2].Cells[2];
                        }
                        else
                        {
                            MessageBox.Show("Reason Already Exists", SW.strCompanyName);
                        }
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        ////private void ProductionEntry()
        ////{
        ////    DataTable Dt = new DataTable();
        ////    Dt = BL.ProductionEntry(textBox1.Text, "Pending", textBox4.Text, "", "");
        ////        if (Dt.Rows.Count > 0)
        ////        {
        ////            GrdPenProEntry.Rows.Clear();
        ////            for (int i = 0; i < Dt.Rows.Count; i++)
        ////            {
        ////                GrdPenProEntry.Rows.Add();
        ////                GrdPenProEntry.Rows[i].Cells[0].Value = Dt.Rows[i]["JobCardNo"].ToString();
        ////                GrdPenProEntry.Rows[i].Cells[1].Value = Convert.ToDateTime(Dt.Rows[i]["JobCardDate"]).ToString("dd/MM/yyyy");
        ////                GrdPenProEntry.Rows[i].Cells[2].Value = Dt.Rows[i]["Itemcode"].ToString();
        ////                GrdPenProEntry.Rows[i].Cells[3].Value = Dt.Rows[i]["ItemName"].ToString();
        ////                GrdPenProEntry.Rows[i].Cells[4].Value = SW.SWGet_Name("CustomerPartNo", "Tbl_itemhd", "ItemCode", Dt.Rows[i]["Itemcode"].ToString());
        ////                GrdPenProEntry.Rows[i].Cells[5].Value = Dt.Rows[i]["PendingQty"].ToString();
        ////                GrdPenProEntry.Rows[i].Cells[6].Value = Dt.Rows[i]["JobCardQty"].ToString();
        ////                //GrdPenProEntry.Rows[i].Cells[7].Value = Dt.Rows[i]["PrdQty"].ToString();
        ////                //GrdPenProEntry.Rows[i].Cells[8].Value = Dt.Rows[i]["AcceptQty"].ToString();
        ////                //GrdPenProEntry.Rows[i].Cells[9].Value = Dt.Rows[i]["ReworkQty"].ToString();
        ////                //GrdPenProEntry.Rows[i].Cells[11].Value = Dt.Rows[i]["RejectQty"].ToString();
                     
        ////            }
                   
        ////        }
        ////}
        ////private void GenMatIssue()
        ////{
        ////    DataTable dt = new DataTable();
        ////    dt = BL.ProductionEntry(textBox1.Text, "GenMatIssue", textBox4.Text, "", "");
        ////    if (dt.Rows.Count > 0)
        ////    {
        ////        int i = 0;
        ////        while (i <= dt.Rows.Count - 1)
        ////        {
        ////            textBox12.Text = dt.Rows[i]["Grnno"].ToString();
        ////            textBox13.Text = dt.Rows[i]["itemcode"].ToString();
        ////            textBox14.Text = dt.Rows[i]["Qty"].ToString();
        ////            textBox15.Text = dt.Rows[i]["YieldQty"].ToString();
                 

        ////            i += 1;
        ////        }
        ////    }
        ////}
        //private void CalculateTotalPrdQty()
        //{
        //    double total = 0;

        //    foreach (DataGridViewRow row in GrdPenProEntry.Rows)
        //    {
        //        if (row.Cells[7].Value != null && !string.IsNullOrEmpty(row.Cells[7].Value.ToString()))
        //        {
        //            double rowVal = 0;
        //            if (double.TryParse(row.Cells[7].Value.ToString(), out rowVal))
        //            {
        //                total += rowVal;
        //            }
        //        }
        //    }

        //    // 1. Show the sum in textBox16 (Standard 4 decimal places)
        //    textBox16.Text = total.ToString("N4");

        //    // 2. Perform the division (e.g., total divided by 7)
        //    double resultDiv = total / 7;

        //    // 3. Round UP the result (0.133 becomes 1)
        //    // We cast to (int) to remove the ".0000" and show a clean whole number
        //    textBox18.Text = Math.Ceiling(resultDiv).ToString();
        //}
        //private void ProductionEntry()
        //{
        //    try
        //    {
        //        DataTable Dt = new DataTable();
        //        // Step 1: Fetch all pending job cards
        //        Dt = BL.ProductionEntry(textBox1.Text, "Pending", textBox4.Text, "", "");

        //        if (Dt.Rows.Count > 0)
        //        {
        //            GrdPenProEntry.Rows.Clear();

        //            for (int i = 0; i < Dt.Rows.Count; i++)
        //            {
        //                // Step 2: Add a row and fill basic Job Card details
        //                GrdPenProEntry.Rows.Add();
        //                string currentItemCode = Dt.Rows[i]["Itemcode"].ToString();

        //                GrdPenProEntry.Rows[i].Cells[0].Value = Dt.Rows[i]["JobCardNo"].ToString();
        //                GrdPenProEntry.Rows[i].Cells[1].Value = Convert.ToDateTime(Dt.Rows[i]["JobCardDate"]).ToString("dd/MM/yyyy");
        //                GrdPenProEntry.Rows[i].Cells[2].Value = currentItemCode;
        //                GrdPenProEntry.Rows[i].Cells[3].Value = Dt.Rows[i]["ItemName"].ToString();

        //                // Fetch Customer Part Number from Item Master
        //                GrdPenProEntry.Rows[i].Cells[4].Value = SW.SWGet_Name("CustomerPartNo", "Tbl_itemhd", "ItemCode", currentItemCode);

        //                GrdPenProEntry.Rows[i].Cells[5].Value = Dt.Rows[i]["PendingQty"].ToString();
        //                GrdPenProEntry.Rows[i].Cells[6].Value = Dt.Rows[i]["JobCardQty"].ToString();
        //                //GrdPenProEntry.Rows[i].Cells[7].Value = Dt.Rows[i]["PrdQty"].ToString();
        //                //GrdPenProEntry.Rows[i].Cells[8].Value = Dt.Rows[i]["AcceptQty"].ToString();
        //                //GrdPenProEntry.Rows[i].Cells[9].Value = Dt.Rows[i]["ReworkQty"].ToString();
        //                //GrdPenProEntry.Rows[i].Cells[11].Value = Dt.Rows[i]["RejectQty"].ToString();
        //                // Step 3: Fetch Material Issue & Yield data for THIS row
        //                // We pass 'i' so the method knows which Grid row to update
        //                FetchAndAssignMatDetails(currentItemCode, i);
                        
        //            }
        //            CalculateTotalPrdQty();
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        MessageBox.Show("Production Entry Error: " + ex.Message);
        //    }
        //}

        //// Single method to handle Data Fetching to avoid repeating code
        //private void FetchAndAssignMatDetails(string itemCode, int rowIndex)
        //{
        //    DataTable dtMat = BL.ProductionEntry(textBox1.Text, "GenMatIssue", textBox4.Text, itemCode, "");

        //    if (dtMat.Rows.Count > 0)
        //    {
        //        // 1. Assign basic details
        //        textBox12.Text = dtMat.Rows[0]["Grnno"].ToString();
        //        textBox13.Text = dtMat.Rows[0]["itemcode"].ToString();
        //        textBox14.Text = dtMat.Rows[0]["Qty"].ToString();
        //        textBox15.Text = dtMat.Rows[0]["YieldQty"].ToString();

        //        // 2. Fetch SquareM
        //        string squareMStr = SW.SWGet_Name("SquareMetre", "tbl_itemhd", "itemcode", dtMat.Rows[0]["itemcode"].ToString()).ToString();
        //        double squareM = 0;
        //        double.TryParse(squareMStr, out squareM);

        //        // 3. Get YieldQty and Calculate
        //        double yieldQty = 0;
        //        double.TryParse(dtMat.Rows[0]["YieldQty"].ToString(), out yieldQty);

        //        // Perform Multiplication
        //        double totalArea = yieldQty * squareM;

        //        // 4. Apply Rounding UP (Ceiling) as discussed
        //        // Example: if totalArea is 0.133, this makes it 1
        //        textBox17.Text = Math.Ceiling(totalArea).ToString();

        //        //// 5. Populate the Grid if needed
        //        //if (GrdPenProEntry.Columns.Count > 7)
        //        //{
        //        //    GrdPenProEntry.Rows[rowIndex].Cells[7].Value = dtMat.Rows[0]["YieldQty"].ToString();
        //        //}
        //    }
        //}
        //private void CalculateTotalPrdQty(string itemCode)
        //{
        ////    double totalPrdQty = 0;

        ////    // 1. Calculate the sum of Prd Qty (Column index 7) from the grid
        ////    foreach (DataGridViewRow row in GrdPenProEntry.Rows)
        ////    {
        ////        if (row.Cells[7].Value != null && !string.IsNullOrEmpty(row.Cells[7].Value.ToString()))
        ////        {
        ////            double rowVal = 0;
        ////            if (double.TryParse(row.Cells[7].Value.ToString(), out rowVal))
        ////            {
        ////                totalPrdQty += rowVal;
        ////            }
        ////        }
        ////    }

        ////    // Update the Total Prd Qty display
        ////    textBox16.Text = totalPrdQty.ToString("N4");

        ////    // 2. Fetch SquareMetre from Database
        ////    object smResult = SW.SWGet_Name("SquareMetre", "tbl_itemhd", "itemcode", itemCode);
        ////    double squareM = 0;
        ////    if (smResult != null) double.TryParse(smResult.ToString(), out squareM);

        ////    // 3. Calculate Consumption (Sq.M)
        ////    double calculatedConsumption = totalPrdQty * squareM;
        ////    double calculatedConsumption1 = calculatedConsumption / 7;
        ////    // 4. Validation: Consumption Sq.M (textBox17) must not be > Expected Yield (textBox15)
        ////    double expectedYield = 0;
        ////    double.TryParse(textBox15.Text, out expectedYield);

        ////    if (calculatedConsumption > expectedYield)
        ////    {
        ////        MessageBox.Show("Validation Alert: Calculated Consumption (" + calculatedConsumption.ToString("N2") +
        ////                        ") is greater than Expected Yield (" + expectedYield.ToString("N2") + ")!",
        ////                        "Input Error", MessageBoxButtons.OK, MessageBoxIcon.Warning);

        ////        textBox17.Text = "0"; // Reset or handle as per your process
        ////    }
        ////    else
        ////    {
        ////        // Apply Round UP logic (0.1 becomes 1)
        ////        textBox17.Text = Math.Ceiling(calculatedConsumption).ToString();
        ////        textBox18.Text = Math.Ceiling(calculatedConsumption1).ToString();
        ////    }
        ////}
        //    // Fix: Force the grid to save current typing into the data buffer

        //    //if (GrdPenProEntry.IsCurrentCellInEditMode)
        //    //{
        //    //    GrdPenProEntry.CommitEdit(DataGridViewDataErrorContexts.Commit);
        //    //    GrdPenProEntry.EndEdit();
        //    //}

        //    double totalPrdQty = 0;

        //    // 1. Calculate Sum from Grid
        //    foreach (DataGridViewRow row in GrdPenProEntry.Rows)
        //    {
        //        if (row.IsNewRow) continue;

        //        // Use FormattedValue as backup if Value is null during edit
        //        object rawVal = row.Cells[7].Value ?? row.Cells[7].FormattedValue;

        //        if (rawVal != null)
        //        {
        //            string cellText = rawVal.ToString().Replace(",", "").Trim();
        //            if (!string.IsNullOrEmpty(cellText))
        //            {
        //                double rowVal = 0;
        //                // Use InvariantCulture to handle decimals correctly without regional commas
        //                if (double.TryParse(cellText, System.Globalization.NumberStyles.Any,
        //                    System.Globalization.CultureInfo.InvariantCulture, out rowVal))
        //                {
        //                    totalPrdQty += rowVal;
        //                }
        //            }
        //        }
        //    }

        //    // Fix: Show as "1000.0000" instead of "1000,00.00"
        //    textBox16.Text = totalPrdQty.ToString("0.0000", System.Globalization.CultureInfo.InvariantCulture);

        //    // 2. Fetch SquareMetre from Database
        //    double squareM = 0;
        //    try
        //    {
        //        object smResult = SW.SWGet_Name("SquareMetre", "tbl_itemhd", "itemcode", itemCode);
        //        if (smResult != null)
        //        {
        //            double.TryParse(smResult.ToString().Replace(",", ""), System.Globalization.NumberStyles.Any,
        //                System.Globalization.CultureInfo.InvariantCulture, out squareM);
        //        }
        //    }
        //    catch { squareM = 0; }

        //    // 3. Logic Calculations
        //    double calcConsum = totalPrdQty * squareM;
        //    double calcYield = calcConsum / 7;

        //    // 4. Fetch Expected Yield from TextBox15
        //    double expectedYield = 0;
        //    double.TryParse(textBox15.Text.Replace(",", ""), System.Globalization.NumberStyles.Any,
        //        System.Globalization.CultureInfo.InvariantCulture, out expectedYield);

        //    // 5. Validation Check
        //    if (calcConsum > expectedYield)
        //    {
        //        MessageBox.Show("Validation Alert: Calculated Consumption (" + calcConsum.ToString("N2") +
        //                        ") is greater than Expected Yield (" + expectedYield.ToString("N2") + ")!",
        //                        "Input Error", MessageBoxButtons.OK, MessageBoxIcon.Warning);

        //        textBox17.Text = "0";
        //        textBox18.Text = "0";
        //    }
        //    else
        //    {
        //        // 6. Apply Custom Rounding (0.6 Threshold: 1.5 -> 1, 1.6 -> 2)
        //        textBox17.Text = CustomRound(calcConsum).ToString();
        //        textBox18.Text = CustomRound(calcYield).ToString();
        //    }
        //}
        private void CalculateTotalPrdQty()
        {
            double sumTotalPrdQty = 0;
            double sumTotalConsumSqM = 0;
            double sumTotalConsumKg = 0;

            foreach (DataGridViewRow row in GrdPenProEntry.Rows)
            {
                if (row.IsNewRow) continue;

                // 1. Get Prd Qty for this specific row
                double rowPrdQty = 0;
                object rawQty = row.Cells[7].Value ?? row.Cells[7].FormattedValue;

                if (rawQty != null)
                {
                    double.TryParse(rawQty.ToString().Replace(",", ""),
                        System.Globalization.NumberStyles.Any,
                        System.Globalization.CultureInfo.InvariantCulture, out rowPrdQty);
                }

                // --- THE "FORDOT" CONDITION: ONLY CALCULATE IF ROW PRD QTY > 0 ---
                if (rowPrdQty > 0)
                {
                    // 2. Get the Item Code for THIS row
                    string rowItemCode = "";
                    if (row.Cells[2].Value != null)
                        rowItemCode = row.Cells[2].Value.ToString().Trim();

                    double rowSquareM = 0;
                    try
                    {
                        object smResult = SW.SWGet_Name("SquareMetre", "tbl_itemhd", "itemcode", rowItemCode);
                        if (smResult != null)
                        {
                            double.TryParse(smResult.ToString().Replace(",", ""),
                                System.Globalization.NumberStyles.Any,
                                System.Globalization.CultureInfo.InvariantCulture, out rowSquareM);
                        }
                    }
                    catch { rowSquareM = 0; }

                    // 3. Perform Math for this row
                    double rowConsumSqM = rowPrdQty * rowSquareM;
                    double rowConsumKg = rowConsumSqM / 7;

                    // FIX: Assign calculated value to the cell correctly
                    row.Cells[13].Value = rowConsumKg.ToString("0.00");

                    // 4. Add to the running totals
                    sumTotalPrdQty += rowPrdQty;
                    sumTotalConsumSqM += rowConsumSqM;
                    sumTotalConsumKg += rowConsumKg;
                }
                else
                {
                    // Reset cell value if Prd Qty is 0 or empty
                    row.Cells[11].Value = "0.00";
                }
            }

            // 5. Update UI (Totals)
            textBox16.Text = sumTotalPrdQty.ToString("0.0000", System.Globalization.CultureInfo.InvariantCulture);

            // 6. Validation against Expected Yield
            double expectedYield = 0;
            double.TryParse(textBox15.Text.Replace(",", ""), System.Globalization.NumberStyles.Any,
                System.Globalization.CultureInfo.InvariantCulture, out expectedYield);

            if (sumTotalConsumSqM > expectedYield && expectedYield > 0)
            {
                MessageBox.Show("Total Consumption (" + sumTotalConsumSqM.ToString("N2") + ") exceeds Expected Yield!",
                                "Input Error", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                textBox17.Text = "0";
                textBox18.Text = "0";
            }
            else
            {
                // 7. Apply your 0.6 threshold rounding logic to total boxes
                textBox17.Text = CustomRound(sumTotalConsumSqM).ToString();
                textBox18.Text = CustomRound(sumTotalConsumKg).ToString();
            }
        }
        // Helper: Your specific 0.6 rounding logic
        private int CustomRound(double value)
        {
            int integerPart = (int)Math.Truncate(value);
            double decimalPart = value - integerPart;

            if (decimalPart >= 0.6)
                return integerPart + 1;
            else
                return integerPart;
        }

        private void ProductionEntry()
        {
            try
            {
                // Step 1: Fetch all pending job cards
                DataTable Dt = BL.ProductionEntry(textBox1.Text, "Pending", textBox4.Text, "", "");

                if (Dt != null && Dt.Rows.Count > 0)
                {
                    GrdPenProEntry.Rows.Clear();
                    string lastItemCode = "";

                    for (int i = 0; i < Dt.Rows.Count; i++)
                    {
                        GrdPenProEntry.Rows.Add();
                        string currentItemCode = Dt.Rows[i]["Itemcode"].ToString();
                        lastItemCode = currentItemCode; // Keep track for the final calculation

                        GrdPenProEntry.Rows[i].Cells[0].Value = Dt.Rows[i]["JobCardNo"].ToString();
                        GrdPenProEntry.Rows[i].Cells[1].Value = Convert.ToDateTime(Dt.Rows[i]["JobCardDate"]).ToString("dd/MM/yyyy");
                        GrdPenProEntry.Rows[i].Cells[2].Value = currentItemCode;
                        GrdPenProEntry.Rows[i].Cells[3].Value = Dt.Rows[i]["ItemName"].ToString();

                        // Fetch Customer Part Number
                        GrdPenProEntry.Rows[i].Cells[4].Value = SW.SWGet_Name("CustomerPartNo", "Tbl_itemhd", "ItemCode", currentItemCode);

                        GrdPenProEntry.Rows[i].Cells[5].Value = Dt.Rows[i]["PendingQty"].ToString();
                        GrdPenProEntry.Rows[i].Cells[6].Value = Dt.Rows[i]["JobCardQty"].ToString();

                        // Step 3: Fetch Material Issue & Yield data for THIS row
                        FetchAndAssignMatDetails(currentItemCode, i);
                    }

                    //// After loop, calculate totals using the last processed item code
                    //CalculateTotalPrdQty(lastItemCode);
                    CalculateTotalPrdQty();
                    SW.SWGridColor(GrdPenProEntry);
                    SW.SWRowHeaderNo(GrdPenProEntry);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Production Entry Error: " + ex.Message);
            }
        }

        private void FetchAndAssignMatDetails(string itemCode, int rowIndex)
        {
            DataTable dtMat = BL.ProductionEntry(textBox1.Text, "GenMatIssue", textBox4.Text, itemCode, "");

            if (dtMat != null && dtMat.Rows.Count > 0)
            {
                // Populate Header TextBoxes
                //textBox12.Text = dtMat.Rows[0]["Grnno"].ToString();
                //textBox13.Text = dtMat.Rows[0]["itemcode"].ToString();
                textBox14.Text = dtMat.Rows[0]["Qty"].ToString();
                textBox15.Text = dtMat.Rows[0]["YieldQty"].ToString();

                //// Get YieldQty for consumption calculation
                //double yieldQty = 0;
                //double.TryParse(dtMat.Rows[0]["YieldQty"].ToString(), out yieldQty);

                //// Calculate Consumption Kg (Assuming divided by 7 based on your logic)
                //double consumptionKg = yieldQty / 7;

                //// Round UP the consumption Kg and display in textBox18
                //textBox18.Text = Math.Ceiling(consumptionKg).ToString();
            }
        }

        private void PendingProductionEntry_Load(object sender, EventArgs e)
        {
            SW.SWFormColor(this);
            SW.SWLabelColor(this);

            SW.SWGridColor(GrdPenProEntry);
            SW.SWRowHeaderNo(GrdPenProEntry);

            SW.SWGridColor(GrdRw);
            SW.SWRowHeaderNo(GrdRw);

            SW.SWGridColor(GrdRej);
            SW.SWRowHeaderNo(GrdRej);

            SW.SetFunctionalrights("Production", "Pending Production Entry");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");

            //DtData1 = new DataTable();
            //DtData1.Columns.Add("EntryNo", typeof(String));
            //DtData1.Columns.Add("ReasonCode", typeof(String));
            //DtData1.Columns.Add("ReasonName", typeof(String));
            //DtData1.Columns.Add("Quantity", typeof(double));
            //DtData1.Columns.Add("Type", typeof(String));
            //DtData1.Columns.Add("SINO", typeof(int));
            //DtData1.Columns.Add("RowNo", typeof(int));

            DtData1 = new DataTable();
            DtData1.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData1.Columns.Add(new DataColumn("MachineCode", typeof(string)));
            DtData1.Columns.Add(new DataColumn("JobCardNo", typeof(string)));
            DtData1.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DtData1.Columns.Add(new DataColumn("RetItemCode", typeof(string)));
            DtData1.Columns.Add(new DataColumn("ReasonCode", typeof(string)));
            DtData1.Columns.Add(new DataColumn("ReasonName", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Quantity", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Type", typeof(string)));
            DtData1.Columns.Add(new DataColumn("SINO", typeof(int)));
            DtData1.Columns.Add(new DataColumn("RowNo", typeof(int)));
            




            //DtData2 = new DataTable();
            //DtData2.Columns.Add("EntryNo", typeof(String));
            //DtData2.Columns.Add("ReasonCode", typeof(String));
            //DtData2.Columns.Add("ReasonName", typeof(String));
            //DtData2.Columns.Add("Quantity", typeof(double));
            //DtData2.Columns.Add("SINO", typeof(int));
            //DtData2.Columns.Add("RowNo", typeof(int));


            DtData2 = new DataTable();
            DtData2.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData2.Columns.Add(new DataColumn("MachineCode", typeof(string)));
            DtData2.Columns.Add(new DataColumn("JobCardNo", typeof(string)));
            DtData2.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DtData2.Columns.Add(new DataColumn("RetItemCode", typeof(string)));
            DtData2.Columns.Add(new DataColumn("ReasonCode", typeof(string)));
            DtData2.Columns.Add(new DataColumn("ReasonName", typeof(string)));
            DtData2.Columns.Add(new DataColumn("Quantity", typeof(string)));
            DtData2.Columns.Add(new DataColumn("SINO", typeof(int)));
            DtData2.Columns.Add(new DataColumn("RowNo", typeof(int)));

            comboBox1.Text = "PC";
        }

        private void textBox4_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PendingProductionEntry");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void textBox4_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {

                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PendingProductionEntry");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void textBox4_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {

                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PendingProductionEntry");
                    FrmV.Show(this);
                    e.Handled = true;

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void CodeGen()
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (textBox4.Text != "")
                    {
                        _intIncNo = SW.SWGetMaxCode("Tbl_PrdEntHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, textBox4.Text);
                        textBox5.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                        textBox7.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                        textBox6.Text = Convert.ToString(SW.STGenAccYear().ToString());

                        if (SW.SWValidateDate(Convert.ToDateTime(textBox7.Text).ToString("MM/dd/yyyy")) == false)
                        {
                            textBox7.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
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
                    if (SW.SWGridValidate(GrdPenProEntry))
                    {
                        ValidateConsumption();
                        double consumptionQty = 0;
                        double.TryParse(textBox17.Text, out consumptionQty);

                        if (consumptionQty <= 0)
                        {
                            MessageBox.Show("Consumption Quantity should be greater than Zero", SW.strCompanyName);
                            textBox17.Focus();
                            return;
                        }
                        foreach (DataGridViewRow row in GrdPenProEntry.Rows)
                        {
                            if (row.IsNewRow) continue;

                            int rowNum = row.Index + 1;

                            // 1. Get Quantities from Main Grid
                            double rejQty = GetCellValue(row.Index, 9);
                            double rewQty = GetCellValue(row.Index, 11);

                            // --- VALIDATE REJECTION DETAILS ---
                            if (rejQty > 0)
                            {
                                // Filter DtData1 to see if reasons exist for THIS specific row
                                // We use "RowNo" because your DataTable_RejReason method saves it
                                DataRow[] rejRows = DtData1.Select("RowNo = " + rowNum);

                                if (rejRows.Length == 0)
                                {
                                    MessageBox.Show("Row " + rowNum + ": Rejection Qty is " + rejQty + " but no reasons were saved in the Rejection Grid.", "Validation Error");
                                    return;
                                }

                                // Check if any ReasonCode inside the DataTable is empty
                                foreach (DataRow dr in rejRows)
                                {
                                    if (string.IsNullOrEmpty(Convert.ToString(dr["ReasonCode"])))
                                    {
                                        MessageBox.Show("Row " + rowNum + ": One of the Rejection Reason Codes is empty.", "Validation Error");
                                        return;
                                    }
                                }
                            }

                            // --- VALIDATE REWORK DETAILS ---
                            if (rewQty > 0)
                            {
                                // Filter DtData2 for this row
                                DataRow[] rewRows = DtData2.Select("RowNo = " + rowNum);

                                if (rewRows.Length == 0)
                                {
                                    MessageBox.Show("Row " + rowNum + ": Rework Qty is " + rewQty + " but no details were saved in the Rework Grid.", "Validation Error");
                                    return;
                                }

                                foreach (DataRow dr in rewRows)
                                {
                                    if (string.IsNullOrEmpty(Convert.ToString(dr["ReasonCode"])))
                                    {
                                        MessageBox.Show("Row " + rowNum + ": One of the Rework Reason Codes is empty.", "Validation Error");
                                        return;
                                    }
                                }
                            }
                        }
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
        private void ValidateConsumption()
        {
            double expectedYield = 0;
            double consumptionSqm = 0;

            // Convert textbox values to numbers
            double.TryParse(textBox15.Text, out expectedYield);
            double.TryParse(textBox17.Text, out consumptionSqm);

            // Validation: Consumption cannot be more than Expected Yield
            if (consumptionSqm > expectedYield)
            {
                MessageBox.Show("Consumption (Sq.M) cannot be greater than Expected Yield (Sq.M)!",
                                "Validation Error", MessageBoxButtons.OK, MessageBoxIcon.Warning);

                textBox17.Text = "0"; // Reset value or handle as needed
                textBox17.Focus();
                return;
            }
        }
        public void ChangeRecord(String StrAction)
        {
            try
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
                else if (StrAction == "Delete")
                {
                    FlagType = "Delete";
                    InsertTable(FlagType);
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }
        //private void InsertTable(string FlagType)
        //{
        //    if (StrAction == "Save")
        //    {
        //        CodeGen();
        //    }
        //    DataTable DtInsert = new DataTable();
        //    DtData.Columns.Clear(); // Remove existing columns
        //    DtData.Rows.Clear();    // Ensure the data is also go
        //    string com = textBox4.Text + textBox5.Text + "/" + textBox6.Text;

        //    DtData.Columns.Add(new DataColumn("EntryNo", typeof(String)));
        //    DtData.Columns.Add(new DataColumn("JobcardNo", typeof(String)));
        //    DtData.Columns.Add(new DataColumn("JobcardDate", typeof(String)));
        //    DtData.Columns.Add(new DataColumn("ItemCode", typeof(String)));
        //    DtData.Columns.Add(new DataColumn("ItemName", typeof(String)));
        //    DtData.Columns.Add(new DataColumn("RetItemCode", typeof(String)));
        //    DtData.Columns.Add(new DataColumn("RetItemName", typeof(String)));
        //    DtData.Columns.Add(new DataColumn("CustomerPartNo", typeof(String)));
        //    DtData.Columns.Add(new DataColumn("PenQty", typeof(String)));
        //    DtData.Columns.Add(new DataColumn("JobQty", typeof(String)));
        //    DtData.Columns.Add(new DataColumn("PrdQty", typeof(String)));
        //    DtData.Columns.Add(new DataColumn("AccQty", typeof(String)));
        //    DtData.Columns.Add(new DataColumn("RejQty", typeof(String)));
        //    DtData.Columns.Add(new DataColumn("RewQty", typeof(String)));
        //    DtData.Columns.Add(new DataColumn("StockQty", typeof(String)));
        //    DtData.Columns.Add(new DataColumn("SINO", typeof(int)));
        //    DtData.Columns.Add(new DataColumn("OpNo", typeof(int)));


        //    //for (int i = 0; i < GrdPenProEntry.RowCount - 1; i++)
        //    //{
        //    //    DRow = DtData.NewRow();
        //    //    DRow["EntryNo"] = Convert.ToString(com);
        //    //    DRow["JobcardNo"] = Convert.ToString(GrdPenProEntry.Rows[i].Cells[0].Value);
        //    //    DRow["JobcardDate"] = Convert.ToString(GrdPenProEntry.Rows[i].Cells[1].Value);
        //    //    DRow["ItemCode"] = Convert.ToString(GrdPenProEntry.Rows[i].Cells[2].Value);
        //    //    DRow["ItemName"] = Convert.ToString(GrdPenProEntry.Rows[i].Cells[3].Value);
        //    //    //string RetItemCode =
        //    //    //    GrdPenProEntry.CurrentRow.Cells[2].Value.ToString().Trim()
        //    //    //    + textBox1.Text.Trim();
        //    //    string baseCode = GrdPenProEntry.CurrentRow.Cells[2].Value.ToString().Trim();
        //    //    string suffix = textBox1.Text.Trim();

        //    //    if (!baseCode.EndsWith("-"))
        //    //        baseCode += "-";

        //    //    string RetItemCode = baseCode + suffix;

        //    //    DRow["RetItemCode"] = Convert.ToString(RetItemCode);

        //    //    //string RetItemName =
        //    //    //  GrdPenProEntry.CurrentRow.Cells[3].Value.ToString().Trim()
        //    //    //  + textBox2.Text.Trim();
        //    //    string baseName = GrdPenProEntry.CurrentRow.Cells[3].Value.ToString().Trim();
        //    //    string suffixName = textBox2.Text.Trim();

        //    //    if (!baseName.EndsWith("-"))
        //    //        baseName += "-";

        //    //    string RetItemName = baseName + suffixName;


        //    //    DRow["RetItemName"] = Convert.ToString(RetItemName);
        //    //    int OpNo = Convert.ToInt16(SW.SWGet_Name("opno", "tbl_flowprocessdt", "retitemcode", RetItemCode));
        //    //    DRow["OpNo"] = Convert.ToString(OpNo);
        //    //    DRow["CustomerPartNo"] = Convert.ToString(GrdPenProEntry.Rows[i].Cells[4].Value);
        //    //    DRow["PenQty"] = Convert.ToString(GrdPenProEntry.Rows[i].Cells[5].Value);
        //    //    DRow["JobQty"] = Convert.ToString(GrdPenProEntry.Rows[i].Cells[6].Value);
        //    //    DRow["PrdQty"] = Convert.ToString(GrdPenProEntry.Rows[i].Cells[7].Value);
        //    //    DRow["AccQty"] = Convert.ToString(GrdPenProEntry.Rows[i].Cells[8].Value);
        //    //    //DRow["RejQty"] = Convert.ToString(GrdPenProEntry.Rows[i].Cells[9].Value);
        //    //    //DRow["RewQty"] = Convert.ToString(GrdPenProEntry.Rows[i].Cells[11].Value);
        //    //    // Default quantities
        //    //    string rejQty = Convert.ToString(GrdPenProEntry.Rows[i].Cells[9].Value);
        //    //    string rewQty = Convert.ToString(GrdPenProEntry.Rows[i].Cells[11].Value);

        //    //    if (string.IsNullOrEmpty(rejQty))
        //    //        rejQty = "0.000000";
        //    //    if (string.IsNullOrEmpty(rewQty))
        //    //        rewQty = "0.000000";

        //    //    DRow["RejQty"] = rejQty;
        //    //    DRow["RewQty"] = rewQty;
        //    //    DRow["StockQty"] = Convert.ToString(GrdPenProEntry.Rows[i].Cells[7].Value);
        //    //    DRow["SINo"] = Convert.ToInt32(i + 1);
        //    //    DtData.Rows.Add(DRow);
        //    //    DtAllocate = DtData;
        //    //}
        //    for (int i = 0; i < GrdPenProEntry.RowCount - 1; i++)
        //    {
        //        decimal prdQty = 0;
        //        decimal.TryParse(
        //            Convert.ToString(GrdPenProEntry.Rows[i].Cells[7].Value),
        //            out prdQty);

        //        if (prdQty > 0)
        //        {
        //            DRow = DtData.NewRow();

        //            DRow["EntryNo"] = com;
        //            DRow["JobcardNo"] = Convert.ToString(GrdPenProEntry.Rows[i].Cells[0].Value);
        //            DRow["JobcardDate"] = Convert.ToString(GrdPenProEntry.Rows[i].Cells[1].Value);
        //            DRow["ItemCode"] = Convert.ToString(GrdPenProEntry.Rows[i].Cells[2].Value);
        //            DRow["ItemName"] = Convert.ToString(GrdPenProEntry.Rows[i].Cells[3].Value);

        //            string baseCode = Convert.ToString(GrdPenProEntry.Rows[i].Cells[2].Value).Trim();
        //            string suffix = textBox1.Text.Trim();
        //            if (!baseCode.EndsWith("-")) baseCode += "-";
        //            string RetItemCode = baseCode + suffix;
        //            DRow["RetItemCode"] = RetItemCode;

        //            string baseName = Convert.ToString(GrdPenProEntry.Rows[i].Cells[3].Value).Trim();
        //            string suffixName = textBox2.Text.Trim();
        //            if (!baseName.EndsWith("-")) baseName += "-";
        //            string RetItemName = baseName + suffixName;
        //            DRow["RetItemName"] = RetItemName;

        //            int OpNo = 0;
        //            int.TryParse(
        //                SW.SWGet_Name("opno", "tbl_flowprocessdt", "retitemcode", RetItemCode),
        //                out OpNo);
        //            DRow["OpNo"] = OpNo;

        //            DRow["CustomerPartNo"] = Convert.ToString(GrdPenProEntry.Rows[i].Cells[4].Value);
        //            DRow["PenQty"] = Convert.ToString(GrdPenProEntry.Rows[i].Cells[5].Value);
        //            DRow["JobQty"] = Convert.ToString(GrdPenProEntry.Rows[i].Cells[6].Value);
        //            DRow["PrdQty"] = prdQty.ToString();
        //            DRow["AccQty"] = Convert.ToString(GrdPenProEntry.Rows[i].Cells[8].Value);

        //            string rejQty = Convert.ToString(GrdPenProEntry.Rows[i].Cells[9].Value);
        //            string rewQty = Convert.ToString(GrdPenProEntry.Rows[i].Cells[11].Value);

        //            if (string.IsNullOrEmpty(rejQty)) rejQty = "0.000000";
        //            if (string.IsNullOrEmpty(rewQty)) rewQty = "0.000000";

        //            DRow["RejQty"] = rejQty;
        //            DRow["RewQty"] = rewQty;
        //            DRow["StockQty"] = prdQty.ToString();
        //            DRow["SINo"] = i + 1;

        //            DtData.Rows.Add(DRow);
        //        }
        //    }



        //    DtAllocate = DtData;
        //    DtAllocate1 = DtData1;
        //    DtAllocate2 = DtData2;



        //    ////DtInsert = BL.PendingProductionEntry(textBox4.Text, com.ToString(), textBox6.Text, textBox7.Text, _intIncNo.ToString(), textBox1.Text,
        //    ////textBox2.Text, SWOT_MFG.MdlAuto.StrUserName, FlagType, DtAllocate, DtAllocate1, DtAllocate2);
        //    //if (GrdPenProEntry.CurrentRow != null &&
        //    //    GrdPenProEntry.CurrentRow.Cells[2].Value != null)
        //    //{

        //    //    //string retItemCode =
        //    //    //    GrdPenProEntry.CurrentRow.Cells[2].Value.ToString().Trim()
        //    //    //    + textBox1.Text.Trim();
        //    //    string baseCode = Convert.ToString(GrdPenProEntry.CurrentRow.Cells[2].Value.ToString().Trim());
        //    //    //string suffix = textBox1.Text.Trim();
        //    //    //if (!baseCode.EndsWith("-")) baseCode += "-";
        //    //    //string RetItemCode = baseCode + suffix;

        //    //    //string MaterialCode = SW.SWGet_Name(
        //    //    //    "MaterialCode",
        //    //    //    "Tbl_FlowProcessAssem",
        //    //    //    "RETITEMCODE",
        //    //    //    RetItemCode
        //    //    //);
        //    //    string MaterialCode = SW.SWGet_NameTwo(
        //    //    "MaterialCode",
        //    //    "Tbl_FlowProcessAssem",
        //    //    "ITEMCODE",
        //    //    baseCode, "OpCode", textBox1.Text
        //    //);


        //    //    if (MaterialCode == "")
        //    //    {
        //    //        DtInsert = BL.PendingProductionEntry(textBox4.Text, com.ToString(), textBox6.Text, textBox7.Text, _intIncNo.ToString(), textBox1.Text,
        //    //        textBox2.Text, SWOT_MFG.MdlAuto.StrUserName, FlagType, DtAllocate, DtAllocate1, DtAllocate2, textBox11.Text, CmbShift.Text,
        //    //        comboBox1.Text, textBox12.Text, textBox13.Text, textBox14.Text, textBox15.Text, textBox16.Text, textBox17.Text, textBox18.Text);


                   
        //    //    }

        //    //    else
        //    //    {
        //    //        DtInsert = BL.PendingProductionEntry1(textBox4.Text, com.ToString(), textBox6.Text, textBox7.Text, _intIncNo.ToString(), textBox1.Text,
        //    //       textBox2.Text, SWOT_MFG.MdlAuto.StrUserName, FlagType, DtAllocate, DtAllocate1, DtAllocate2, textBox11.Text, CmbShift.Text, comboBox1.Text, textBox12.Text, textBox13.Text, textBox14.Text, textBox15.Text, textBox16.Text, textBox17.Text, textBox18.Text);
        //    //    }
        //    //}
        //    if (GrdPenProEntry.CurrentRow != null && GrdPenProEntry.CurrentRow.Cells[2].Value != null)
        //    {
        //        string baseCode = GrdPenProEntry.CurrentRow.Cells[2].Value.ToString().Trim();
        //        string MaterialCode = "";

        //        try
        //        {
        //            // Attempt to get the MaterialCode
        //            MaterialCode = SW.SWGet_NameTwo(
        //                "MaterialCode",
        //                "Tbl_FlowProcessAssem",
        //                "ITEMCODE",
        //                baseCode,
        //                "OpCode",
        //                textBox1.Text
        //            );
        //        }
        //        catch (Exception)
        //        {
        //            // If "No row at position 0" happens, it means MaterialCode wasn't found.
        //            // We set it to empty so it follows your 'if (MaterialCode == "")' logic.
        //            MaterialCode = "";
        //        }

        //        // Now proceed with your existing logic safely
        //        if (string.IsNullOrEmpty(MaterialCode))
        //        {
        //            // Logic for PendingProductionEntry (Normal)
        //            DtInsert = BL.PendingProductionEntry(
        //                textBox4.Text, com.ToString(), textBox6.Text, textBox7.Text,
        //                _intIncNo.ToString(), textBox1.Text, textBox2.Text,
        //                SWOT_MFG.MdlAuto.StrUserName, FlagType, DtAllocate, DtAllocate1,
        //                DtAllocate2, textBox11.Text, CmbShift.Text, comboBox1.Text,
        //                textBox12.Text, textBox13.Text, textBox14.Text, textBox15.Text,
        //                textBox16.Text, textBox17.Text, textBox18.Text
        //            );
        //        }
        //        else
        //        {
        //            // Logic for PendingProductionEntry1 (Alternative)
        //            DtInsert = BL.PendingProductionEntry1(
        //                textBox4.Text, com.ToString(), textBox6.Text, textBox7.Text,
        //                _intIncNo.ToString(), textBox1.Text, textBox2.Text,
        //                SWOT_MFG.MdlAuto.StrUserName, FlagType, DtAllocate, DtAllocate1,
        //                DtAllocate2, textBox11.Text, CmbShift.Text, comboBox1.Text,
        //                textBox12.Text, textBox13.Text, textBox14.Text, textBox15.Text,
        //                textBox16.Text, textBox17.Text, textBox18.Text
        //            );
        //        }
        //    }
        //    ErrorResult = BL.checkErrorinDatatable(DtInsert);
        //    if (ErrorResult == "No Error" || ErrorResult == "No Records")
        //    {
        //        MessageBox.Show("Production No" + " " + _intIncNo + " " + "" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);


        //        SW.SetFunctionalrights("Production", "Pending Production Entry");
        //        SW.SWFormButtonStatus(this, StrAction);
        //        StrAction = "Save";
        //        BtnSubmit.Text = "&Submit";
        //        DtData.Rows.Clear();
        //        DtData1.Rows.Clear();
        //        DtData2.Rows.Clear();
        //        GrdPenProEntry.Rows.Clear();
        //        GrdRej.Rows.Clear();
        //        GrdRw.Rows.Clear();
       
        //        SW.SWCntrlsClear(this);

        //        if (textBox4.Text == "")
        //        {
        //            SW.SWGetUserLocation(MdlAuto.StrUserName, textBox4, textBox3);
        //        }

        //       // FillGrid();
        //        CodeGen();
        //        textBox4.Focus();
        //        comboBox1.Text = "PC";
        //    }
        //    else
        //    {
        //        MessageBox.Show("Error Result :" + ErrorResult.ToString());
        //    }
        //}
        private void InsertTable(string FlagType)
        {
            // 1. Ensure Grid is finished editing so values are captured
            if (GrdPenProEntry.IsCurrentCellInEditMode)
            {
                GrdPenProEntry.CommitEdit(DataGridViewDataErrorContexts.Commit);
                GrdPenProEntry.EndEdit();
            }

            if (StrAction == "Save")
            {
                CodeGen();
            }

            DataTable DtInsert = new DataTable();
            DtData.Columns.Clear();
            DtData.Rows.Clear();

            string com = textBox4.Text + textBox5.Text + "/" + textBox6.Text;

            // Define Columns
            DtData.Columns.Add(new DataColumn("EntryNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("JobcardNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("JobcardDate", typeof(String)));
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("ItemName", typeof(String)));
            DtData.Columns.Add(new DataColumn("RetItemCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("RetItemName", typeof(String)));
            DtData.Columns.Add(new DataColumn("CustomerPartNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("PenQty", typeof(String)));
            DtData.Columns.Add(new DataColumn("JobQty", typeof(String)));
            DtData.Columns.Add(new DataColumn("PrdQty", typeof(String)));
            DtData.Columns.Add(new DataColumn("AccQty", typeof(String)));
            DtData.Columns.Add(new DataColumn("RejQty", typeof(String)));
            DtData.Columns.Add(new DataColumn("RewQty", typeof(String)));
            DtData.Columns.Add(new DataColumn("StockQty", typeof(String)));
            DtData.Columns.Add(new DataColumn("ConsumptionSqmt", typeof(String)));
            DtData.Columns.Add(new DataColumn("Status", typeof(String)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));
            DtData.Columns.Add(new DataColumn("OpNo", typeof(int)));

            // 2. Loop through Grid to fill DtData
            for (int i = 0; i < GrdPenProEntry.RowCount - 1; i++)
            {
                decimal prdQty = 0;
                decimal.TryParse(Convert.ToString(GrdPenProEntry.Rows[i].Cells[7].Value), out prdQty);

                if (prdQty > 0)
                {
                    DataRow DRow = DtData.NewRow();

                    DRow["EntryNo"] = com;
                    DRow["JobcardNo"] = Convert.ToString(GrdPenProEntry.Rows[i].Cells[0].Value);
                    DRow["JobcardDate"] = Convert.ToString(GrdPenProEntry.Rows[i].Cells[1].Value);
                    DRow["ItemCode"] = Convert.ToString(GrdPenProEntry.Rows[i].Cells[2].Value);
                    DRow["ItemName"] = Convert.ToString(GrdPenProEntry.Rows[i].Cells[3].Value);

                    string baseCode = Convert.ToString(GrdPenProEntry.Rows[i].Cells[2].Value).Trim();
                    //string suffix = textBox1.Text.Trim();
                    //if (!baseCode.EndsWith("-")) baseCode += "-";
                    //string RetItemCode = baseCode + suffix;
                    string RetItemCode = SW.SWGet_NameTwo("RetItemCode", "Tbl_FlowProcessdt", "itemcode", baseCode, "opcode", textBox1.Text);
                    DRow["RetItemCode"] = RetItemCode;

                    string baseName = Convert.ToString(GrdPenProEntry.Rows[i].Cells[3].Value).Trim();
                    //string suffixName = textBox2.Text.Trim();
                    //if (!baseName.EndsWith("-")) baseName += "-";
                    //string RetItemName = baseName + suffixName;
                    string RetItemName = SW.SWGet_NameTwo("RetItemName", "Tbl_FlowProcessdt", "itemcode", baseCode, "opcode", textBox1.Text);
                    string Status = SW.SWGet_NameTwo("Status", "Tbl_FlowProcessdt", "itemcode", baseCode, "opcode", textBox1.Text);
                    DRow["RetItemName"] = RetItemName;

                    int OpNo = 0;
                    int.TryParse(SW.SWGet_Name("opno", "tbl_flowprocessdt", "retitemcode", RetItemCode), out OpNo);
                    DRow["OpNo"] = OpNo;

                    DRow["CustomerPartNo"] = Convert.ToString(GrdPenProEntry.Rows[i].Cells[4].Value);
                    DRow["PenQty"] = Convert.ToString(GrdPenProEntry.Rows[i].Cells[5].Value);
                    DRow["JobQty"] = Convert.ToString(GrdPenProEntry.Rows[i].Cells[6].Value);
                    DRow["PrdQty"] = prdQty.ToString();
                    DRow["AccQty"] = Convert.ToString(GrdPenProEntry.Rows[i].Cells[8].Value);

                    string rejQty = Convert.ToString(GrdPenProEntry.Rows[i].Cells[9].Value);
                    string rewQty = Convert.ToString(GrdPenProEntry.Rows[i].Cells[11].Value);

                    if (string.IsNullOrEmpty(rejQty)) rejQty = "0.000000";
                    if (string.IsNullOrEmpty(rewQty)) rewQty = "0.000000";

                    DRow["RejQty"] = rejQty;
                    DRow["RewQty"] = rewQty;
                    DRow["StockQty"] = prdQty.ToString();
                    DRow["ConsumptionSqmt"] = Convert.ToString(GrdPenProEntry.Rows[i].Cells[13].Value);
                    DRow["Status"] = Status;
                    DRow["SINo"] = i + 1;

                    DtData.Rows.Add(DRow);
                }
            }

            // 3. Validation: Stop if no rows were added
            if (DtData.Rows.Count == 0)
            {
                MessageBox.Show("Please enter a Production Quantity greater than 0.", "Validation Error", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            DtAllocate = DtData;
            DtAllocate1 = DtData1;
            DtAllocate2 = DtData2;

            // 4. NEW LOGIC: Using DtAllocate instead of CurrentRow to avoid "No row at position 0"
            if (DtAllocate != null && DtAllocate.Rows.Count > 0)
            {
                // We take the ItemCode from the first valid row in your table
                string baseCode = DtAllocate.Rows[0]["ItemCode"].ToString().Trim();
                string MaterialCode = "";

                try
                {
                    MaterialCode = SW.SWGet_NameTwo("MaterialCode", "Tbl_FlowProcessAssem", "ITEMCODE", baseCode, "OpCode", textBox1.Text);
                }
                catch { MaterialCode = ""; }

                // Logic for which Procedure to call
                if (string.IsNullOrEmpty(MaterialCode))
                {
                    DtInsert = BL.PendingProductionEntry(textBox4.Text, com, textBox6.Text, textBox7.Text, _intIncNo.ToString(), textBox1.Text, textBox2.Text, SWOT_MFG.MdlAuto.StrUserName, FlagType, DtAllocate, DtAllocate1, DtAllocate2, textBox11.Text, CmbShift.Text, comboBox1.Text, textBox12.Text, textBox13.Text, textBox14.Text, textBox15.Text, textBox16.Text, textBox17.Text, textBox18.Text);
                }
                else
                {
                    DtInsert = BL.PendingProductionEntry1(textBox4.Text, com, textBox6.Text, textBox7.Text, _intIncNo.ToString(), textBox1.Text, textBox2.Text, SWOT_MFG.MdlAuto.StrUserName, FlagType, DtAllocate, DtAllocate1, DtAllocate2, textBox11.Text, CmbShift.Text, comboBox1.Text, textBox12.Text, textBox13.Text, textBox14.Text, textBox15.Text, textBox16.Text, textBox17.Text, textBox18.Text);
                }
            }

            ErrorResult = BL.checkErrorinDatatable(DtInsert);

            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                // 5. Safety: Check DtInsert count before showing MessageBox
                string successDetails = (DtInsert != null && DtInsert.Rows.Count > 0) ? DtInsert.Rows[0][0].ToString() : "";

                MessageBox.Show("Production No " + _intIncNo + " " + successDetails, SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                // Reset Form logic...
                SW.SetFunctionalrights("Production", "Pending Production Entry");
                SW.SWFormButtonStatus(this, StrAction);
                StrAction = "Save";
                BtnSubmit.Text = "&Submit";
                DtData.Rows.Clear();
                DtData1.Rows.Clear();
                DtData2.Rows.Clear();
                GrdPenProEntry.Rows.Clear();
                GrdRej.Rows.Clear();
                GrdRw.Rows.Clear();
                SW.SWCntrlsClear(this);

                if (textBox4.Text == "")
                {
                    SW.SWGetUserLocation(MdlAuto.StrUserName, textBox4, textBox3);
                }

                CodeGen();
                textBox4.Focus();
                comboBox1.Text = "PC";
            }
            else
            {
                MessageBox.Show("Error Result: " + ErrorResult);
            }
        }
        private void GrdPenProEntry_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
               
                if (Convert.ToDouble(GrdPenProEntry.CurrentRow.Cells[11].Value) > 0 && Convert.ToString(GrdPenProEntry.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdPenProEntry.CurrentCell.ColumnIndex == 12)
                    {
                        TxtInnProdNo.Text = textBox4.Text + textBox5.Text + '/' + textBox6.Text;
                        TxtInnProdDate.Text = textBox7.Text;
                        TxtInnRwQty.Text = Convert.ToString(GrdPenProEntry.CurrentRow.Cells[11].Value);
                        GrpRwReason.BringToFront();
                        GrpRwReason.Visible = true;
                      
                        if (DtData2.Rows.Count >= 1)
                        {
                            FillRewReasonGrid(DtData2, "DtData2");
                        }
                    }
                }
                if (Convert.ToDouble(GrdPenProEntry.CurrentRow.Cells[9].Value) > 0 && Convert.ToString(GrdPenProEntry.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdPenProEntry.CurrentCell.ColumnIndex == 10)
                    {
                        TxtProdNo.Text = textBox4.Text + textBox5.Text + '/' + textBox6.Text;
                        TxtProdDate.Text = textBox7.Text;
                        TxtInnRejQty.Text = Convert.ToString(GrdPenProEntry.CurrentRow.Cells[9].Value);
                        GrpRejReason.BringToFront();
                        GrpRejReason.Visible = true;
                       


                        if (DtData1.Rows.Count >= 1)
                        {
                            FillRejReasonGrid(DtData1, "DtData1");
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
        private void FillRewReasonGrid(DataTable DataTab, string st)
        {
            try
            {
                if (!string.IsNullOrEmpty(Convert.ToString(GrdPenProEntry.CurrentRow.Cells[0].Value)))
                {
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtData2")
                    {
                        GrdRw.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData2.Rows[inti]["ProductionNo"].ToString() == textBox5.Text))//+ "/" + textBox6.Text.Trim())) // & (DtData2.Rows[inti]["MachineCode"].ToString() == Convert.ToString(GrdPrd.CurrentRow.Cells[0].Value)) & (DtData2.Rows[inti]["JobCardNo"].ToString() == Convert.ToString(GrdPenProEntry.CurrentRow.Cells[0].Value)) & (DtData2.Rows[inti]["PartNo"].ToString() == Convert.ToString(GrdPenProEntry.CurrentRow.Cells[1].Value)) & (DtData2.Rows[inti]["RetItemCode"].ToString() == Convert.ToString(GrdPenProEntry.CurrentRow.Cells[4].Value)))
                            {
                                GrdRw.Rows.Add();
                                GrdRw.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["ReasonCode"].ToString();
                                GrdRw.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["ReasonName"].ToString();
                                GrdRw.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["Quantity"].ToString();
                                intr += 1;
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FillRejReasonGrid(DataTable DataTab, string st)
        {
            try
            {
                if (!string.IsNullOrEmpty(Convert.ToString(GrdPenProEntry.CurrentRow.Cells[0].Value)))
                {
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtData1")
                    {
                        GrdRej.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {

                            if ((DtData1.Rows[inti]["ProductionNo"].ToString() == textBox5.Text))//+ "/" + textBox6.Text.Trim())) //& (DtData5.Rows[inti]["MachineCode"].ToString() == Convert.ToString(GrdPrd.CurrentRow.Cells[0].Value)) & (DtData5.Rows[inti]["JobCardNo"].ToString() == Convert.ToString(GrdPenProEntry.CurrentRow.Cells[0].Value)) & (DtData5.Rows[inti]["PartNo"].ToString() == Convert.ToString(GrdPenProEntry.CurrentRow.Cells[1].Value)) & (DtData5.Rows[inti]["RetItemCode"].ToString() == Convert.ToString(GrdPenProEntry.CurrentRow.Cells[4].Value)))
                            {
                                GrdRej.Rows.Add();
                                GrdRej.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["ReasonCode"].ToString();
                                GrdRej.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["ReasonName"].ToString();
                                GrdRej.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["Quantity"].ToString();
                                GrdRej.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["Type"].ToString();
                                intr += 1;
                            }
                        }
                    }
                }

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdRw_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdRw.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("RewReason");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PendingProductionEntry");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void GrdRw_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdRw.CurrentCell.ColumnIndex == 0)
                {
                    LblRewHelp.Visible = true;
                }
                if (GrdRw.RowCount > 1)
                {
                    LblRewDelRow.Visible = true;
                }
                else
                {
                    LblRewDelRow.Visible = false;
                }

                if (Convert.ToString(GrdRw.CurrentRow.Cells[0].Value) == "")
                {
                    GrdRw.CurrentRow.Cells[2].ReadOnly = true;
                }
                else
                {
                    GrdRw.CurrentRow.Cells[2].ReadOnly = false;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void GrdRw_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdRw.RowCount > 1)
                {
                    LblRewDelRow.Visible = true;
                }
                else
                {
                    LblRewDelRow.Visible = false;
                }
                LblRewHelp.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void GrdRw_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdRw, 0, 13);
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdRw.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("RewReason");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PendingProductionEntry");
                        FrmV.Show(this);
                    }
                }
                if (e.KeyCode == Keys.F2)
                {
                    //String MachineCode, JobCardNo, RetItemCode;
                    //MachineCode = Convert.ToString(GrdPrd.CurrentRow.Cells[0].Value);
                    //JobCardNo = Convert.ToString(GrdJobcard.CurrentRow.Cells[0].Value);
                    //RetItemCode = Convert.ToString(GrdJobcard.CurrentRow.Cells[4].Value);
                    RewReasonDataDelF2(DtData2, "", "", "");//MachineCode, JobCardNo, RetItemCode);
                    SW.STRowDelete(GrdRw);
                }
                SW.SWRowHeaderNo(GrdRw);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }
        private void RewReasonDataDelF2(DataTable DT2, String MachineCode, String JobCardNo, String RetItemCode)
        {
            try
            {
                string VntSchNo = Convert.ToString(textBox4.Text) + Convert.ToString(textBox5.Text) + "/" + Convert.ToString(textBox6.Text);
                int j = 0;
                j = DT2.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData2.Rows[j - 1]["EntryNo"].ToString() == VntSchNo))// & (DtData2.Rows[j - 1]["MachineCode"].ToString() == MachineCode) & (DtData2.Rows[j - 1]["JobCardNo"].ToString() == JobCardNo) & (DtData2.Rows[j - 1]["RetItemCode"].ToString() == RetItemCode)))
                        {
                            DtData2.Rows.Remove(DtData2.Rows[j - 1]);
                        }
                        j -= 1;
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

        private void GrdRw_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    if (GrdRw.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("RewReason");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PendingProductionEntry");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void GrdRw_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdRw);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void GrdRej_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdRej.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("RejReason");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PendingProductionEntry");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void GrdRej_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdRej);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void GrdRej_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdRej.CurrentCell.ColumnIndex == 0)
                {
                    LblRejHelp.Visible = true;
                }
                if (GrdRej.RowCount > 1)
                {
                    LblRejDelRow.Visible = true;
                }
                else
                {
                    LblRejDelRow.Visible = false;
                }

                if (Convert.ToString(GrdRej.CurrentRow.Cells[0].Value) == "")
                {
                    GrdRej.CurrentRow.Cells[2].ReadOnly = true;
                }
                else
                {
                    GrdRej.CurrentRow.Cells[2].ReadOnly = false;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void GrdRej_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdRej.RowCount > 1)
                {
                    LblRejDelRow.Visible = true;
                }
                else
                {
                    LblRejDelRow.Visible = false;
                }
                LblRejHelp.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void GrdRej_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdRej, 0, 13);
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdRej.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("RejReason");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PendingProductionEntry");
                        FrmV.Show(this);
                    }
                }
                if (e.KeyCode == Keys.F2)
                {
                    //String MachineCode, JobCardNo, RetItemCode;
                    //MachineCode = Convert.ToString(GrdPrd.CurrentRow.Cells[0].Value);
                    //JobCardNo = Convert.ToString(GrdJobcard.CurrentRow.Cells[0].Value);
                    //RetItemCode = Convert.ToString(GrdJobcard.CurrentRow.Cells[4].Value);
                    RejReasonDataDelF2(DtData1, "", "", "");// MachineCode, JobCardNo, RetItemCode);
                    SW.STRowDelete(GrdRej);
                }
                SW.SWRowHeaderNo(GrdRej);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }
        private void RejReasonDataDelF2(DataTable DT2, String MachineCode, String JobCardNo, String RetItemCode)
        {
            try
            {
                string VntSchNo = Convert.ToString(textBox4.Text) + Convert.ToString(textBox5.Text) + "/" + Convert.ToString(textBox6.Text);
                int j = 0;
                j = DT2.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData1.Rows[j - 1]["EntryNo"].ToString() == VntSchNo ))//& (DtData5.Rows[j - 1]["MachineCode"].ToString() == MachineCode) & (DtData5.Rows[j - 1]["JobCardNo"].ToString() == JobCardNo) & (DtData5.Rows[j - 1]["RetItemCode"].ToString() == RetItemCode)))
                        {
                            DtData1.Rows.Remove(DtData1.Rows[j - 1]);
                        }
                        j -= 1;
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

        private void BtnRejOk_Click(object sender, EventArgs e)
        {

            try
            {
                Double RejQty = Convert.ToDouble(GrdPenProEntry.CurrentRow.Cells[9].Value);
                Double count = 0.0;
                Double a = 0.0;

                for (int i = 0; i < GrdRej.Rows.Count - 1; i++)
                {
                    if (Convert.ToString(GrdRej.Rows[i].Cells[0].Value) == "" || Convert.ToString(GrdRej.Rows[i].Cells[0].Value) == null)
                    {
                        MessageBox.Show("Reason Code should not be empty", SW.strCompanyName);
                        GrdRej.Rows[i].Cells[2].Value = 0.00;
                        GrdRej.Rows.Clear();
                        goto Skip;
                    }
                    else
                    {
                        count = Convert.ToDouble(GrdRej.Rows[i].Cells[2].Value);
                        a = a + count;
                    }
                }
                if (RejQty == a)
                {
                    DataTable_RejReason();
                    //GrdPrd.Visible = false;
                    //GrpPart.Visible = true;
                    GrpRejReason.Visible = false;
                    //GrdPart.Visible = false;
                    //lblhelp.Visible = false;
                    //lblhelp1.Visible = false;
                    //lbldate.Visible = false;
                    //LblInsRow.Visible = false;
                    //LblDelRow.Visible = false;
                }
                else
                {
                    MessageBox.Show("Check the Rejection Quantity::" + RejQty, SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    GrdRej.CurrentRow.Cells[2].Selected = true;
                }
            Skip:
                return;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }
        private void RejReasonDataDel(DataTable DT2)
        {
            try
            {
                string VntSchNo;
                VntSchNo = Convert.ToString(textBox4.Text) + Convert.ToString(textBox5.Text) + "/" + Convert.ToString(textBox6.Text);
                int j = 0;
                j = DT2.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        //string MachineCode = Convert.ToString(GrdPrd.CurrentRow.Cells[0].Value);
                        //string JobCardNo = Convert.ToString(GrdJobcard.CurrentRow.Cells[0].Value);
                        //string RetItemCode = Convert.ToString(GrdJobcard.CurrentRow.Cells[4].Value);
                        if ((DtData1.Rows[j - 1]["EntryNo"].ToString() == VntSchNo))// & (DtData5.Rows[j - 1]["MachineCode"].ToString() == MachineCode) & (DtData5.Rows[j - 1]["JobCardNo"].ToString() == JobCardNo) & (DtData5.Rows[j - 1]["RetItemCode"].ToString() == RetItemCode)))
                        {
                            DtData1.Rows.Remove(DtData1.Rows[j - 1]);
                        }
                        j -= 1;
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
        public void DataTable_RejReason()
        {
            try
            {
                string com = textBox4.Text + textBox5.Text + '/' + textBox6.Text;
                RejReasonDataDel(DtData1);

                for (int i = 0; i < GrdRej.RowCount - 1; i++)
                {
                    DRow1 = DtData1.NewRow();
                    DRow1["EntryNo"] = Convert.ToString(com);
                    DRow1["MachineCode"] = Convert.ToString(textBox11.Text);
                    DRow1["JobCardNo"] = Convert.ToString(GrdPenProEntry.CurrentRow.Cells[0].Value);
                    DRow1["ItemCode"] = Convert.ToString(GrdPenProEntry.CurrentRow.Cells[2].Value);
                    string baseCode = GrdPenProEntry.CurrentRow.Cells[2].Value.ToString().Trim();
                    string suffix = textBox1.Text.Trim();

                    if (!baseCode.EndsWith("-"))
                        baseCode += "-";

                    string RetItemCode = baseCode + suffix;

                    DRow1["RetItemCode"] = Convert.ToString(RetItemCode);
                    DRow1["ReasonCode"] = Convert.ToString(GrdRej.Rows[i].Cells[0].Value);
                    DRow1["ReasonName"] = Convert.ToString(GrdRej.Rows[i].Cells[1].Value);
                    DRow1["Quantity"] = Convert.ToString(GrdRej.Rows[i].Cells[2].Value);
                    DRow1["Type"] = Convert.ToString(GrdRej.Rows[i].Cells[3].Value);
                    DRow1["SINO"] = Convert.ToInt16(i + 1);
                    DRow1["RowNo"] = Convert.ToInt16(GrdPenProEntry.CurrentCell.RowIndex + 1);
                    DtData1.Rows.Add(DRow1);
                    DtAllocate1 = DtData1;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void BtnRejCancel_Click(object sender, EventArgs e)
        {
            try
            {
                //GrdPrd.Visible = false;
                //GrpPart.Visible = true;
                GrpRejReason.Visible = false;
                //GrdPart.Visible = false;
                //GrpBin.Visible = false;
                GrdRej.Rows.Clear();
                //lblhelp.Visible = false;
                //lblhelp1.Visible = false;
                //lbldate.Visible = false;
                //LblInsRow.Visible = false;
                //LblDelRow.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void btnrwsave_Click(object sender, EventArgs e)
        {
            try
            {
                Double RewQty = Convert.ToDouble(GrdPenProEntry.CurrentRow.Cells[11].Value);
                Double count = 0.0;
                Double a = 0.0;

                for (int i = 0; i < GrdRw.Rows.Count - 1; i++)
                {
                    if (Convert.ToString(GrdRw.Rows[i].Cells[0].Value) == "" || Convert.ToString(GrdRw.Rows[i].Cells[0].Value) == null)
                    {
                        MessageBox.Show("Reason Code should not be empty", SW.strCompanyName);
                        GrdRw.Rows[i].Cells[2].Value = 0.00;
                        GrdRw.Rows.Clear();
                        goto Skip;
                    }
                    else
                    {
                        count = Convert.ToDouble(GrdRw.Rows[i].Cells[2].Value);
                        a = a + count;
                    }
                }
                if (RewQty == a)
                {
                    DataTable_RewReason();
                    //GrdPrd.Visible = false;
                    //GrpPart.Visible = true;
                    GrpRwReason.Visible = false;
                    //GrdPart.Visible = false;
                    //lblhelp.Visible = false;
                    //lblhelp1.Visible = false;
                    //lbldate.Visible = false;
                    //LblInsRow.Visible = false;
                    //LblDelRow.Visible = false;
                }
                else
                {
                    MessageBox.Show("Check the Rework Quantity::" + RewQty, SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    GrdRw.CurrentRow.Cells[2].Selected = true;
                }
            Skip:
                return;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }
        private void RewReasonDataDel(DataTable DT2)
        {
            try
            {
                string VntSchNo;
                VntSchNo = Convert.ToString(textBox4.Text) + Convert.ToString(textBox5.Text) + "/" + Convert.ToString(textBox6.Text);
                int j = 0;
                j = DT2.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        //string MachineCode = Convert.ToString(GrdPrd.CurrentRow.Cells[0].Value);
                        //string JobCardNo = Convert.ToString(GrdJobcard.CurrentRow.Cells[0].Value);
                        //string RetItemCode = Convert.ToString(GrdJobcard.CurrentRow.Cells[4].Value);
                        if ((DtData2.Rows[j - 1]["EntryNo"].ToString() == VntSchNo))// & (DtData4.Rows[j - 1]["MachineCode"].ToString() == MachineCode) & (DtData4.Rows[j - 1]["JobCardNo"].ToString() == JobCardNo) & (DtData4.Rows[j - 1]["RetItemCode"].ToString() == RetItemCode)))
                        {
                            DtData2.Rows.Remove(DtData2.Rows[j - 1]);
                        }
                        j -= 1;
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
        public void DataTable_RewReason()
        {
            try
            {
                string com = textBox4.Text + textBox5.Text + '/' + textBox6.Text;
                RewReasonDataDel(DtData2);
                for (int i = 0; i < GrdRw.RowCount - 1; i++)
                {
                    //DRow2 = DtData2.NewRow();
                    //DRow2["EntryNo"] = Convert.ToString(com);
                    //DRow2["ReasonCode"] = Convert.ToString(GrdRw.Rows[i].Cells[0].Value);
                    //DRow2["ReasonName"] = Convert.ToString(GrdRw.Rows[i].Cells[1].Value);
                    //DRow2["Quantity"] = Convert.ToString(GrdRw.Rows[i].Cells[2].Value);
                    //DRow2["SINO"] = Convert.ToInt16(i + 1);
                    //DRow2["RowNo"] = Convert.ToInt16(GrdPenProEntry.CurrentCell.RowIndex + 1);
                    //DtData2.Rows.Add(DRow2);
                    //DtAllocate2 = DtData2;

                    DRow2 = DtData2.NewRow();
                    DRow2["EntryNo"] = Convert.ToString(com);
                    DRow2["MachineCode"] = Convert.ToString(textBox11.Text);
                    DRow2["JobCardNo"] = Convert.ToString(GrdPenProEntry.CurrentRow.Cells[0].Value);
                    DRow2["ItemCode"] = Convert.ToString(GrdPenProEntry.CurrentRow.Cells[2].Value);
                    string baseCode = GrdPenProEntry.CurrentRow.Cells[2].Value.ToString().Trim();
                    string suffix = textBox1.Text.Trim();

                    if (!baseCode.EndsWith("-"))
                        baseCode += "-";

                    string RetItemCode = baseCode + suffix;

                    DRow2["RetItemCode"] = Convert.ToString(RetItemCode); 
                    DRow2["ReasonCode"] = Convert.ToString(GrdRw.Rows[i].Cells[0].Value);
                    DRow2["ReasonName"] = Convert.ToString(GrdRw.Rows[i].Cells[1].Value);
                    DRow2["Quantity"] = Convert.ToString(GrdRw.Rows[i].Cells[2].Value);
                    DRow2["SINO"] = Convert.ToInt16(i + 1);
                    DRow2["RowNo"] = Convert.ToInt16(GrdPenProEntry.CurrentCell.RowIndex + 1);
                    DtData2.Rows.Add(DRow2);
                    DtAllocate2 = DtData2;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnRwCancel_Click(object sender, EventArgs e)
        {
            try
            {
                GrpRwReason.Visible = false;
                GrdRw.Rows.Clear();
                
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void DTP6_ValueChanged(object sender, EventArgs e)
        {

        }

        private void DTP6_Validated(object sender, EventArgs e)
        {

        }

        private void TxtTo_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtTo_Enter(object sender, EventArgs e)
        {

        }

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void TxtTo_Leave(object sender, EventArgs e)
        {

        }

        private void TxtFrom_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtFrom_Enter(object sender, EventArgs e)
        {

        }

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void TxtFrom_Leave(object sender, EventArgs e)
        {

        }

        private void textBox10_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("EntryNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PendingProductionEntry");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void textBox10_Enter(object sender, EventArgs e)
        {

        }

        private void textBox10_Leave(object sender, EventArgs e)
        {

        }

        private void textBox10_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {

                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("EntryNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PendingProductionEntry");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void textBox10_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {

                    Callsearch("EntryNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PendingProductionEntry");
                    FrmV.Show(this);
                    e.Handled = true;

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFrom_Enter_1(object sender, EventArgs e)
        {
            try
            {
                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtFrom.Text = "01/04/" + SW.AccountYear().Substring(0, 4);
                        TxtFrom.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                            {
                                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                                TxtTo.Focus();
                            }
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

        private void TxtFrom_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtFrom);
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFrom_Leave_1(object sender, EventArgs e)
        {
            try
            {
                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtFrom.Text = "01/04/" + SW.AccountYear().Substring(0, 4);
                        TxtFrom.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                            {
                                TxtFrom.Text = "01/04/" + SW.AccountYear().Substring(0, 4);
                                TxtFrom.Focus();
                            }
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

        private void TxtFrom_VisibleChanged(object sender, EventArgs e)
        {
            try
            {
                DataTable DT = new DataTable();
                if (TxtFrom.Text != "")
                {
                    if (TxtTo.Text != "")
                    {
                        if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                        {
                            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        }
                        //if (TxtTo.Text.Length == 10)
                        //{
                        //    DT = BL.ProductionEntry("TxtChanged", TxtSProduct.Text, TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear, TxtSJobcard.Text, TxtSItem.Text);
                        //    Grdedit.DataSource = DT;
                        //}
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

        private void dateTimePicker3_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtFrom.Text = Convert.ToDateTime(dateTimePicker3.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void dateTimePicker3_Validated(object sender, EventArgs e)
        {

            try
            {
                if (TxtFrom.Text != "")
                {
                    if (TxtTo.Text != "")
                    {
                        if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                        {
                            TxtFrom.Text = "01/04/" + SW.AccountYear().Substring(0, 4);
                            TxtFrom.Focus();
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

        private void TxtTo_Enter_1(object sender, EventArgs e)
        {
            try
            {
               
                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        TxtTo.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                            {
                                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                                TxtTo.Focus();
                            }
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

        private void TxtTo_Leave_1(object sender, EventArgs e)
        {
            try
            {
                if (TxtTo.Text != "")
                {
                    if (TxtTo.Text.Length < 10)
                    {
                        SW.IsDate(TxtTo.Text);
                        TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        TxtTo.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                            {
                                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                                TxtTo.Focus();
                            }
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

        private void TxtTo_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtTo);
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTo_TextChanged_1(object sender, EventArgs e)
        {
            try
            {
                DataTable DT = new DataTable();
                if (TxtFrom.Text != "")
                {
                    if (TxtTo.Text != "")
                    {
                        if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                        {
                            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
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

        private void dateTimePicker2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtTo.Text = Convert.ToDateTime(dateTimePicker2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void dateTimePicker2_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtTo.Text != "")
                {
                    if (TxtFrom.Text != "")
                    {
                        if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text), "From Date") == false)
                        {
                            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                            TxtTo.Focus();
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

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            TxtFrom.Text = "01/04/" + SW.AccountYear().Substring(0, 4);
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            textBox10.Clear();
            textBox9.Clear();
            FillGrid();
        }
        private void FillGrid()
        {
            try
            {
                DataTable DTFillGrid = new DataTable();
                DTFillGrid = BL.ProductionEntry(textBox10.Text, "FillGrid", "", "", "");

                if (DTFillGrid.Rows.Count > 0)
                {
                    Grdedit.DataSource = DTFillGrid;
                    SW.SWRowHeaderNo(Grdedit);
                }
                else
                {
                    Grdedit.DataSource = DTFillGrid;
                    Grdedit.Refresh();
                }
               
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void FillGrid1()
        {
            try
            {
                DataTable DTFillGrid = new DataTable();
                DTFillGrid = BL.ProductionEntry("", "FillGrid1", TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear);


                if (DTFillGrid.Rows.Count > 0)
                {
                    Grdedit.DataSource = DTFillGrid;
                    SW.SWRowHeaderNo(Grdedit);
                }
                else
                {
                    Grdedit.DataSource = DTFillGrid;
                    Grdedit.Refresh();
                }


            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtFrom.Text = "01/04/" + SW.AccountYear().Substring(0, 4);
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                textBox10.Clear();
                textBox9.Clear();
                FillGrid1();
               
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }      
        }

        private void Grdedit_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(Grdedit);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void Grdedit_Sorted(object sender, EventArgs e)
        {
            SW.SWRowHeaderNo(Grdedit);
        }
        public void DisplayHeaderTable(String Type, String EntryNo)
        {
            try
            {
                DataTable dt = new DataTable();
                dt = BL.ProductionEntry(EntryNo,"SelectHd",  "", "", "");
                if (dt.Rows.Count > 0)
                {
                    int i = 0;
                    while (i <= dt.Rows.Count - 1)
                    {
                        if (Convert.ToString(dt.Rows[i]["ProductionDate"]) == "")
                        {
                            textBox7.Text = "";
                        }
                        else
                        {
                            textBox7.Text = (Convert.ToDateTime(dt.Rows[i]["ProductionDate"]).ToString("dd/MM/yyyy"));
                        }
                        textBox4.Text = dt.Rows[i]["LocationCode"].ToString();
                        textBox3.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", textBox4.Text);
                        textBox5.Text = dt.Rows[i]["ProductionNo"].ToString();
                        textBox6.Text = dt.Rows[i]["AccYear"].ToString();
                        textBox1.Text = dt.Rows[i]["OpCode"].ToString();
                        textBox2.Text = SW.SWGet_Name("OperationName", "tbl_operation", "OperationCode", textBox1.Text);
                        textBox11.Text = dt.Rows[i]["MachineCode"].ToString();
                        textBox8.Text = SW.SWGet_Name("MachineName", "tbl_machinehd", "MachineCode", textBox11.Text);
                        CmbShift.Text = dt.Rows[i]["Shift"].ToString();
                        textBox12.Text = dt.Rows[i]["Grnno"].ToString();
                        textBox13.Text = dt.Rows[i]["itemcode"].ToString();
                        textBox14.Text = dt.Rows[i]["Quantity"].ToString();
                        textBox15.Text = dt.Rows[i]["YieldQuantity"].ToString();
                        textBox16.Text = dt.Rows[i]["TotalPrdQty"].ToString();
                        textBox17.Text = dt.Rows[i]["ConsumptionSqm"].ToString();
                        textBox18.Text = dt.Rows[i]["Consumptionkg"].ToString();
                        i += 1;
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayRej(String Type, String EntryNo)
        {
            try
            {
                DtData1 = BL.ProductionEntry(EntryNo,Type, "", "", "");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayRew(String Type, String EntryNo)
        {
            try
            {
                DtData2 = BL.ProductionEntry( EntryNo,Type, "", "", "");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDtTable(String Type, String EntryNo)
        {
            try
            {
                Type = "SelectDt";
                DataTable dt = new DataTable();
                dt = BL.ProductionEntry(EntryNo,Type, "", "", "");
                //if (dt.Rows.Count > 0)
                //{
                //    GrdPenProEntry.Rows.Clear();
                //    int i = 0;
                //    while (i < dt.Rows.Count)
                //    {
                //        GrdPenProEntry.Rows[i].Cells[0].Value = dt.Rows[i]["JobcardNo"].ToString();
                //        GrdPenProEntry.Rows[i].Cells[1].Value = SW.SWGet_Name("Jobcarddate", "tbl_jobcard", "JobcardNo", dt.Rows[i]["JobcardNo"].ToString()); //dt.Rows[i]["JobcardDate"].ToString();
                //        GrdPenProEntry.Rows[i].Cells[2].Value = dt.Rows[i]["PartNo"].ToString();
                //        GrdPenProEntry.Rows[i].Cells[3].Value = dt.Rows[i]["PartName"].ToString();
                //        GrdPenProEntry.Rows[i].Cells[4].Value = SW.SWGet_Name("CustomerPartNo", "tbl_itemhd", "itemcode", dt.Rows[i]["PartNo"].ToString());
                //        GrdPenProEntry.Rows[i].Cells[5].Value = "0.00"; //dt.Rows[i]["PendingQty"].ToString();
                //        GrdPenProEntry.Rows[i].Cells[6].Value = "0.00";//dt.Rows[i]["JobCardQty"].ToString();
                //        GrdPenProEntry.Rows[i].Cells[7].Value = dt.Rows[i]["PrdQty"].ToString();
                //        GrdPenProEntry.Rows[i].Cells[8].Value = dt.Rows[i]["AcceptQty"].ToString();
                //        GrdPenProEntry.Rows[i].Cells[9].Value = dt.Rows[i]["RejectQty"].ToString();
                //        GrdPenProEntry.Rows[i].Cells[11].Value = dt.Rows[i]["ReworkQty"].ToString();
                //        GrdPenProEntry.Rows[i].Cells[13].Value = dt.Rows[i]["ConsumptionSqmt"].ToString();
                //        i += 1;
                //    }
                //}
                if (dt.Rows.Count > 0)
                {
                    GrdPenProEntry.Rows.Clear();

                    foreach (DataRow dr in dt.Rows)
                    {
                        // 1. Add a new row and get its index
                        int rowIndex = GrdPenProEntry.Rows.Add();
                        DataGridViewRow row = GrdPenProEntry.Rows[rowIndex];

                        // 2. Fill the cells using the new row reference
                        row.Cells[0].Value = dr["JobcardNo"].ToString();
                        row.Cells[1].Value = SW.SWGet_Name("Jobcarddate", "tbl_jobcard", "JobcardNo", dr["JobcardNo"].ToString());
                        row.Cells[2].Value = dr["PartNo"].ToString();
                        row.Cells[3].Value = dr["PartName"].ToString();
                        row.Cells[4].Value = SW.SWGet_Name("CustomerPartNo", "tbl_itemhd", "itemcode", dr["PartNo"].ToString());

                        row.Cells[5].Value = "0.0000";
                        row.Cells[6].Value = "0.0000";
                        row.Cells[7].Value = dr["PrdQty"].ToString();
                        row.Cells[8].Value = dr["AcceptQty"].ToString();
                        row.Cells[9].Value = dr["RejectQty"].ToString();

                        // Rejection Reason Cell (Col 10) - Reset to "Click" or "Saved"
                        row.Cells[10].Value = "Saved";

                        row.Cells[11].Value = dr["ReworkQty"].ToString();

                        // Rework Reason Cell (Col 12)
                        row.Cells[12].Value = "Saved";

                        row.Cells[13].Value = dr["ConsumptionSqmt"].ToString();

                        // 3. Apply your "Lock" logic here if PenQty is 0
                        // If the data coming from the DB has 0 pending, you can lock it immediately
                        // double pen = Convert.ToDouble(dr["PendingQty"]); 
                        // if (pen <= 0) row.ReadOnly = true;
                    }
                    SW.SWGridColor(GrdPenProEntry);
                    SW.SWRowHeaderNo(GrdPenProEntry);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }
      
        private void Grdedit_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {

                Blayer BLDel = new Blayer();
                if (Convert.ToString(Grdedit.CurrentRow.Cells["EntryNo"].Value) != "")
                {
                    if (Grdedit.CurrentCell.ColumnIndex == 0)
                    {

                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        SW.SetFunctionalrights("Production", "Production Entry");
                        SW.SWFormButtonStatus(this, StrAction);
                        //textBox4.Text = Grdedit.CurrentRow.Cells["LocationCode"].Value.ToString();
                        //textBox3.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", textBox4.Text);
                        string sp = (Convert.ToString(Grdedit.CurrentRow.Cells["EntryNo"].Value));
                        string[] sps;
                        sps = sp.Split("/".ToCharArray());
                        textBox5.Text = sps[0].Substring(Convert.ToInt32(textBox4.Text.Length));
                        textBox6.Text = sps[1];
                        DisplayHeaderTable("SelectHd", Convert.ToString(Grdedit.CurrentRow.Cells["EntryNo"].Value));
                        DisplayDtTable("SelectMachine", Convert.ToString(Grdedit.CurrentRow.Cells["EntryNo"].Value));
                        DisplayRew("SelectRew", Convert.ToString(Grdedit.CurrentRow.Cells["EntryNo"].Value));
                        DisplayRej("SelectRej", Convert.ToString(Grdedit.CurrentRow.Cells["EntryNo"].Value));
                        Tab.SelectedTab = Tab1;
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (Grdedit.CurrentCell.ColumnIndex == 1)
                    {
                        MessageBox.Show("Delete not allowed", CompanyName);
                        return;
                    //    SW.SetFunctionalrights("Production", "Pending Production Entry");
                    //    SW.SWFormButtonStatus(this, "Delete");


                    //    if (MdlAuto.StrDelete == "0")
                    //    {
                    //        MessageBox.Show("Delete not allowed", CompanyName);
                    //        return;
                    //    }


                    //    DataTable DtInc = new DataTable();
                    //    DataTable DtMaxInc = new DataTable();

                  
                    //    StrAction = "Delete";
                       
                           

                    //            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    //            {
                    //                //textBox4.Text = Grdedit.CurrentRow.Cells["LocationCode"].Value.ToString();
                    //                textBox5.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", textBox4.Text);
                    //                string sp = (Convert.ToString(Grdedit.CurrentRow.Cells["EntryNo"].Value));
                    //                string[] sps;
                    //                sps = sp.Split("/".ToCharArray());
                    //                textBox5.Text = sps[0].Substring(Convert.ToInt32(textBox4.Text.Length));
                    //                textBox6.Text = sps[1];
                    //                String StrDeleteErrorResult;
                    //                DataTable DeleteDtData = new DataTable();
                    //                DeleteDtData = BL.ProductionEntry(sp, "Delete", "", "", "");
                    //                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                    //                if (StrDeleteErrorResult == "547")
                    //                {
                    //                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
                    //                }
                    //                else if (StrDeleteErrorResult == "No Error")
                    //                {
                    //                    MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                    //                }
                    //                else
                    //                {
                    //                    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                    //                }


                    //                DtData.Rows.Clear();
                    //                DtData1.Rows.Clear();
                    //                DtData2.Rows.Clear();

                    //                GrdPenProEntry.Rows.Clear();
                    //                GrdRej.Rows.Clear();
                    //                GrdRw.Rows.Clear();
                    //                SW.SWCntrlsClear(this);
                    //                SW.SWGetUserLocation(MdlAuto.StrUserName, textBox4, textBox3);
                    //                CodeGen();
                    //                FillGrid();
                    //            }

                            
                        
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }        
        }

        private void Tab_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (Tab.SelectedTab.Text == "Edit")
                {
                    DtData.Rows.Clear();
                    DtData1.Rows.Clear();
                    DtData2.Rows.Clear();


                    GrdPenProEntry.Rows.Clear();
                    GrdRej.Rows.Clear();
                    GrdRw.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    SW.SetFunctionalrights("Production", "Production Entry");
                    StrAction = "Save";
              
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    SW.SWGetUserLocation(MdlAuto.StrUserName, textBox4, textBox3);
                    CodeGen();
                    comboBox1.Text = "PC";

                }
                if (StrAction == "Cancel")
                {
                    DtData.Rows.Clear();
                    DtData1.Rows.Clear();
                    DtData2.Rows.Clear();

                    GrdPenProEntry.Rows.Clear();
                    GrdRej.Rows.Clear();
                    GrdRw.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    SW.SWGetUserLocation(MdlAuto.StrUserName, textBox4, textBox3);
                    CodeGen();
                    TxtFrom.Text = "01/04/" + SW.AccountYear().Substring(0, 4);
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    FillGrid();
                    comboBox1.Text = "PC";
                }

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void textBox11_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Machine");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PendingProductionEntry");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void textBox11_Enter(object sender, EventArgs e)
        {

        }

        private void textBox11_Leave(object sender, EventArgs e)
        {

        }

        private void textBox11_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {

                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Machine");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PendingProductionEntry");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void textBox11_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {

                    Callsearch("Machine");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PendingProductionEntry");
                    FrmV.Show(this);
                    e.Handled = true;

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbShift_Enter(object sender, EventArgs e)
        {
            try
            {
                String StrGradeName = "";
                CmbShift.Items.Clear();
                DataTable Dt = new DataTable();
                Dt = BL.SelectShiftMaster("", "Fill");
                if (Dt.Rows.Count > 0)
                {
                    for (int i = 0; i < Dt.Rows.Count; i++)
                    {
                        StrGradeName = Dt.Rows[i]["ShiftName"].ToString();

                        if (StrGradeName != "" && StrGradeName != null)
                        {
                            CmbShift.Items.Add(StrGradeName);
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

        private void CmbShift_KeyDown(object sender, KeyEventArgs e)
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

        private void CmbShift_KeyPress(object sender, KeyPressEventArgs e)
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Production", "Production Entry");
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    DtData.Rows.Clear();
                    DtData1.Rows.Clear();
                    DtData2.Rows.Clear();
                    GrdPenProEntry.Rows.Clear();
                    GrdRej.Rows.Clear();
                    GrdRw.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    textBox4.Focus();
                    FillGrid();
                    SW.SWGetUserLocation(MdlAuto.StrUserName, textBox4, textBox3);
                    CodeGen();
                    comboBox1.Text = "PC";

                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void textBox10_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (textBox10.Text != "")
                {
                    //GrdSJobOrderEdit.Rows.Clear();
                    DataTable dt = new DataTable();
                    dt = BL.ShearingPlan(textBox10.Text, "SelectIndex", "", "", "");

                    if (dt.Rows.Count > 0)
                    {
                        Grdedit.DataSource = dt;
                        SW.SWRowHeaderNo(Grdedit);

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

        private void textBox1_TextChanged(object sender, EventArgs e)
        {

        }

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }

        private void textBox12_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("IssueNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PendingProductionEntry");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void textBox12_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {

                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("IssueNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PendingProductionEntry");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void textBox12_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {

                    Callsearch("IssueNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PendingProductionEntry");
                    FrmV.Show(this);
                    e.Handled = true;

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void textBox15_Leave(object sender, EventArgs e)
        {
            double totalMax = 0;
            double.TryParse(textBox16.Text, out totalMax); // Total-ah check pannuthu

            double enteredYield = 0;
            double.TryParse(textBox15.Text, out enteredYield);

            if (enteredYield > totalMax)
            {
                MessageBox.Show("Error: Yield Quantity exceeds Total Production Quantity (" + totalMax.ToString("N4") + ").",
                                "Invalid Input", MessageBoxButtons.OK, MessageBoxIcon.Error);

                textBox15.Text = totalMax.ToString("N4"); // Auto-correct to Max
                textBox15.Focus();
            }
        }

        private void GrdPenProEntry_CellValueChanged(object sender, DataGridViewCellEventArgs e)
        {
            ////// 1. Ensure it's the Prd Qty column (Index 7) and not the header row (Index >= 0)
            ////if (e.ColumnIndex == 7 && e.RowIndex >= 0)
            ////{
            ////    // 2. Get the Item Code from the same row (Assuming Item Code is in Column Index 2)
            ////    if (GrdPenProEntry.Rows[e.RowIndex].Cells[2].Value != null)
            ////    {
            ////        string itemCode = GrdPenProEntry.Rows[e.RowIndex].Cells[2].Value.ToString();

            ////        // 3. Call the updated calculation method
            ////        CalculateTotalPrdQty(itemCode);
            ////    }
            ////}
            // //Safety check to prevent the "1 or 2 times" zero reset glitch
            //if (isCalculating) return;

            //if (e.ColumnIndex == 7 && e.RowIndex >= 0)
            //{
            //    try
            //    {
            //        isCalculating = true;
            //        if (GrdPenProEntry.Rows[e.RowIndex].Cells[2].Value != null)
            //        {
            //            string itemCode = GrdPenProEntry.Rows[e.RowIndex].Cells[2].Value.ToString().Trim();
            //            CalculateTotalPrdQty(itemCode);
            //        }
            //    }
            //    catch (Exception ex)
            //    {
            //        // Log error if needed: MessageBox.Show(ex.Message);
            //    }
            //    finally
            //    {
            //        isCalculating = false;
            //    }
            //}
        }

        private void GrdPenProEntry_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
        //    //if (isCalculating) return;

        //    //// Column 7 is Prd Qty
        //    //if (e.ColumnIndex == 7 && e.RowIndex >= 0)
        //    //{
        //    //    try
        //    //    {
        //    //        isCalculating = true;
        //    //        // No need to pass itemCode; the function will scan the grid row-by-row
        //    //        CalculateTotalPrdQty();
        //    //    }
        //    //    catch (Exception ex)
        //    //    {
        //    //        // Optional: MessageBox.Show(ex.Message);
        //    //    }
        //    //    finally
        //    //    {
        //    //        isCalculating = false;
        //    //    }
        //    //}
        //    if (isCalculating) return;

        //    try
        //    {
        //        isCalculating = true;

        //        // --- 1. Validation for Prd Qty vs Pending Qty (Column 7) ---
        //        if (e.ColumnIndex == 7 && e.RowIndex >= 0)
        //        {
        //            double penQty = GetCellValue(e.RowIndex, 5);
        //            double prdQty = GetCellValue(e.RowIndex, 7);

        //            if (prdQty > penQty)
        //            {
        //                MessageBox.Show("Prd Qty cannot exceed Pending Qty!", "Validation Error");
        //                GrdPenProEntry.Rows[e.RowIndex].Cells[7].Value = 0;
        //            }
        //            CalculateTotalPrdQty();
        //        }

        //        // --- 2. NEW: Validation for Acc Qty vs Prd Qty (Column 8) ---
        //        if (e.ColumnIndex == 8 && e.RowIndex >= 0)
        //        {
        //            double prdQty = GetCellValue(e.RowIndex, 7);
        //            double accQty = GetCellValue(e.RowIndex, 8);

        //            if (accQty > prdQty)
        //            {
        //                MessageBox.Show("Accepted Qty (" + accQty + ") cannot be greater than Production Qty (" + prdQty + ")!",
        //                                "Input Error", MessageBoxButtons.OK, MessageBoxIcon.Warning);

        //                GrdPenProEntry.Rows[e.RowIndex].Cells[8].Value = 0;
        //                GrdPenProEntry.Rows[e.RowIndex].Cells[9].Value = 0; // Reset Rejection
        //            }
        //            else
        //            {
        //                // AUTOFILL REJECTION: Rej Qty = Prd Qty - Acc Qty
        //                double rejQty = prdQty - accQty;
        //                GrdPenProEntry.Rows[e.RowIndex].Cells[9].Value = rejQty.ToString("0.0000");
        //            }
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        // Log error
        //    }
        //    finally
        //    {
        //        isCalculating = false;
        //    }
            if (isCalculating) return;

    try
    {
        isCalculating = true;

        // --- 1. Validation for Prd Qty vs Pending Qty (Column 7) ---
        if (e.ColumnIndex == 7 && e.RowIndex >= 0)
        {
            double penQty = GetCellValue(e.RowIndex, 5);
            double prdQty = GetCellValue(e.RowIndex, 7);

            if (prdQty > penQty)
            {
                MessageBox.Show("Prd Qty cannot exceed Pending Qty!", "Validation Error");
                GrdPenProEntry.Rows[e.RowIndex].Cells[7].Value = 0;
            }
            CalculateTotalPrdQty();
        }

        // --- 2. Validation for Acc Qty (Col 8) OR Rew Qty (Col 11) ---
        if ((e.ColumnIndex == 8 || e.ColumnIndex == 11) && e.RowIndex >= 0)
        {
            double prdQty = GetCellValue(e.RowIndex, 7);
            double accQty = GetCellValue(e.RowIndex, 8);
            double rewQty = GetCellValue(e.RowIndex, 11); // Rework Qty

            // Check if (Accepted + Rework) exceeds Production
            if ((accQty + rewQty) > prdQty)
            {
                MessageBox.Show("Total of Accepted and Rework (" + (accQty + rewQty) + 
                                ") cannot exceed Production Qty (" + prdQty + ")!",
                                "Input Error", MessageBoxButtons.OK, MessageBoxIcon.Warning);

                // Reset the cell that was just edited
                GrdPenProEntry.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = 0;
                
                // Recalculate Rej Qty based on the reset
                double freshAcc = GetCellValue(e.RowIndex, 8);
                double freshRew = GetCellValue(e.RowIndex, 11);
                GrdPenProEntry.Rows[e.RowIndex].Cells[9].Value = (prdQty - (freshAcc + freshRew)).ToString("0.0000");
            }
            else
            {
                // AUTO-CALCULATE REJECTION: Rej = Prd - (Acc + Rew)
                double rejQty = prdQty - (accQty + rewQty);
                GrdPenProEntry.Rows[e.RowIndex].Cells[9].Value = rejQty.ToString("0.0000");
            }
        }
    }
    catch (Exception ex)
    {
        // Log error
    }
    finally
    {
        isCalculating = false;
    }
        }
        private double GetCellValue(int rowIndex, int colIndex)
        {
            double val = 0;
            object raw = GrdPenProEntry.Rows[rowIndex].Cells[colIndex].Value;
            if (raw != null)
            {
                double.TryParse(raw.ToString().Replace(",", ""), System.Globalization.NumberStyles.Any,
                    System.Globalization.CultureInfo.InvariantCulture, out val);
            }
            return val;
        }

        private void GrdPenProEntry_CellBeginEdit(object sender, DataGridViewCellCancelEventArgs e)
        {
            //// Acc Qty is Column Index 8
            //if (e.ColumnIndex == 8 && e.RowIndex >= 0)
            //{
            //    double penQty = GetCellValue(e.RowIndex, 5); 
            //    double prdQty = GetCellValue(e.RowIndex, 7); 
            //    double accQty = GetCellValue(e.RowIndex, 8); 
            //    double rejQty = GetCellValue(e.RowIndex, 9); 
            //    double rewQty = GetCellValue(e.RowIndex, 11);

            //    // --- THE VALIDATION RULE ---
            //    // Acc Qty is only allowed if Pen Qty > 0 AND Prd Qty > 0
            //    if (penQty <= 0 || prdQty <= 0)
            //    {
            //        e.Cancel = true; // Stop the edit

            //        if (penQty <= 0)
            //        {
            //            MessageBox.Show("Cannot enter Acc Qty because Pending Qty is 0.", "Input Restricted");
            //        }
            //        else
            //        {
            //            MessageBox.Show("Please enter a Production Quantity (Prd Qty) first.", "Input Required");
            //        }
            //    }
            //}
            // 1. Check if the user is clicking any of the production-related columns
            if (e.ColumnIndex == 7 || e.ColumnIndex == 8 || e.ColumnIndex == 9 || e.ColumnIndex == 11)
            {
                if (e.RowIndex >= 0)
                {
                    double penQty = GetCellValue(e.RowIndex, 5); // Pending Qty
                    double prdQty = GetCellValue(e.RowIndex, 7); // Production Qty

                    // --- RULE 1: If Pending Qty is 0, NOTHING is editable ---
                    if (penQty <= 0)
                    {
                        e.Cancel = true;
                        MessageBox.Show("This row is locked because Pending Quantity is 0.", "Input Restricted");
                        return;
                    }

                    // --- RULE 2: If Pending Qty > 0, but user clicks Acc/Rej/Rew without Prd Qty ---
                    if (e.ColumnIndex == 8 || e.ColumnIndex == 9 || e.ColumnIndex == 11)
                    {
                        if (prdQty <= 0)
                        {
                            e.Cancel = true;
                            MessageBox.Show("Please enter a Production Quantity (Prd Qty) first.", "Input Required");
                            return;
                        }
                    }
                }
            }
        }


        //private void GrdPenProEntry_CurrentCellDirtyStateChanged(object sender, EventArgs e)
        //{
        //    if (GrdPenProEntry.IsCurrentCellDirty)
        //    {
        //        GrdPenProEntry.CommitEdit(DataGridViewDataErrorContexts.Commit);
        //    }
        //}
        
      
    }
}
