using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Drawing.Printing;
using C1.Win.C1FlexGrid;
using System.IO;


namespace SWOT_MFG
{
    public partial class FrmInOutStockMovement : Form
    {
        
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        int _intIncNo;
        String StrAction, StrErrorResult;
        DataTable dt = new DataTable();
        DataTable DtData1 = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        DataTable DtAllocate2 = new DataTable();
        DataTable DtData2 = new DataTable();
        DataRow DRow;
        DataRow DRow1;
        public FrmInOutStockMovement()
        {
            InitializeComponent();
        }

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {

                case "Item":

                    SW.SWComSearch("ItemMasterCallsearch", "ItemMaster", "Item", "", "", "", "", "", "", "", "", "");

                    break;
             


            }
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {

                case "Item":
                    //TxtItemCode .Text = FrmViewNew.listvar;
                    //TxtItemName .Text = FrmViewNew.ListSubVar;
                    //TxtCustomerPartNo.Text = FrmViewNew.ListSubVar1;
                    break;
               



            }
        }

  

      

        private void TxtItemCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("Item");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "InOutStockMovement");
                FrmV.ShowDialog(this);
               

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
              
               
                        if (SW.ValidateForm(this))
                        {
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                            }
                        }
                  
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertInOutStock(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertInOutStock(StrFlagtype);
            }
        }
        private void InsertInOutStock(string Flagtype)
        {
                DataTable DtAllocate = new DataTable();
                for (int i = 0; i < FlxGrdINStock .Rows.Count - 2; i++)
                {
                    DRow = DtData1.NewRow();

                    DRow["JobCardBarCodeNo"] = Convert.ToString(FlxGrdINStock[i + 2, 1]);
                    DRow["ItemCode"] = Convert.ToString(FlxGrdINStock[i + 2, 2]);
                    DRow["ItemName"] = Convert.ToString(FlxGrdINStock[i + 2, 3]);
                    DRow["CustomerPartNo"] = Convert.ToString(FlxGrdINStock[i + 2, 4]);
                    DRow["TransactionType"] = Convert.ToString(FlxGrdINStock[i + 2, 5]);
                    DRow["Qty"] = Convert.ToString(FlxGrdINStock[i + 2, 6]);
                    DRow["DeviceID"] = Convert.ToString(FlxGrdINStock[i + 2, 7]);
                    var entrydate = SW.SWDateNow();

                    DRow["Date"] = Convert.ToString(FlxGrdINStock[i + 2, 8]); ;
                    DRow["Time"] = Convert.ToString(FlxGrdINStock[i + 2, 9]); ;
                    DRow["DescriptionProcess"] = Convert.ToString(FlxGrdINStock[i + 2, 10]);
                    DRow["RetItemCode"] = Convert.ToString(FlxGrdINStock[i + 2, 11]);
                    
                    DtData1.Rows.Add(DRow);
                    DtAllocate = DtData1;
                }

                DtAllocate = DtData1;
                dt = BL.InsertInOutStockMovement(DtAllocate, SWOT_MFG.MdlAuto.StrUserName, MdlAuto.StrAccYear, Convert.ToString(SW.SWDateNow()), Flagtype);
                StrErrorResult = BL.checkErrorinDatatable(dt);
                if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
                {
                    MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    SW.SWCntrlsClear(this);
                    SW.SetFunctionalrights("Stores", "InOutStockMovement");
                    StrAction = "Save";

                    SW.SWFormButtonStatus(this, "Save");
                    FlxGrdINStock.Rows.Count = 2;
                    //TxtTariffCode.Focus();
                    //FillGrid();
                    FlxGrdINStock.Rows.Count = 3;
                    DtData1.Rows.Clear();
                    DtAllocate.Rows.Clear();
                }
                else
                {
                    MessageBox.Show("Error Result :" + StrErrorResult.ToString());
                }
            
         
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            FlxGrdINStock.Rows.Count = 2;
            FlxGrdINStock.Rows.Count = 3;
            DtData1.Rows.Clear();
        }

        private void FrmInOutStockMovement_Load(object sender, EventArgs e)
        {
            FlxGrdINStock.Rows.Count = 3;
            FlxGrdINStock.Rows.Fixed = 2;
            FlxGrdINStock.Cols.Count = 12;
            FlxGrdINStock.Rows[0].AllowMerging = true;
            FlxGrdINStock[1, 0] = "SL No.";
            FlxGrdINStock[1, 1] = "JobCard BarCodeNo";
            FlxGrdINStock[1, 2] = "Item code";
            FlxGrdINStock[1, 3] = "Item Name";
            FlxGrdINStock[1, 4] = "Customer PartNo";
            FlxGrdINStock[1, 5] = "Transaction Type";
            FlxGrdINStock[1, 6] = "Qty";
            FlxGrdINStock[1, 7] = "Device ID";
            FlxGrdINStock[1, 8] = "Entry Date";
            FlxGrdINStock[1, 9] = "Entry Time";
            FlxGrdINStock[1, 10] = "Description Process";
            // GridnonreturnableR1t[0, 10] = "EntryDate";
            FlxGrdINStock[1, 11] = "Return Item Code";

            // GridnonreturnableRpt[0, 14] = "DcType";
            FlxGrdINStock.Cols[1].Width = 120;
            FlxGrdINStock.Cols[2].Width = 150;
            FlxGrdINStock.Cols[3].Width = 150;
            FlxGrdINStock.Cols[4].Width = 150;
            FlxGrdINStock.Cols[5].Width = 150;
            FlxGrdINStock.Cols[6].Width = 150;
            FlxGrdINStock.Cols[7].Width = 150;
            FlxGrdINStock.Cols[8].Width = 150;
            FlxGrdINStock.Cols[9].Width = 150;
            FlxGrdINStock.Cols[10].Width = 150;
            FlxGrdINStock.Cols[11].Width = 150;

            C1.Win.C1FlexGrid.CellStyle C5 = this.FlxGrdINStock.Styles.Add("Col");
            C5.ForeColor = Color.Red;

            C1.Win.C1FlexGrid.CellStyle C51 = this.FlxGrdINStock.Styles.Add("Col66");

            FlxGrdINStock.AllowMerging = AllowMergingEnum.FixedOnly;
            C5.Font = new Font("Arial", 11, FontStyle.Bold);
            FlxGrdINStock.AllowMerging = AllowMergingEnum.FixedOnly;
            C51.TextAlign = TextAlignEnum.CenterCenter;
            int r = FlxGrdINStock.Cols.Count;
        

                for (int i = 1; i < r; i++)
                {

                    FlxGrdINStock[0, i] = "IN OUT STOCK MOVEMENT";

                }
                FlxGrdINStock.Rows[0].TextAlign = TextAlignEnum.CenterCenter; 
            //GrdINStock.TabIndex = 0;
            //GrdINStock.Focus();
            //GrdINStock.CurrentCell = GrdINStock.Rows[0].Cells[0];

           // GrdINStock.Rows[0].Cells[0].Selected = true;
            DtData1.Columns.Add(new DataColumn("JobCardBarCodeNo", typeof(string)));
            DtData1.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DtData1.Columns.Add(new DataColumn("ItemName", typeof(string)));
            DtData1.Columns.Add(new DataColumn("CustomerPartNo", typeof(string)));
           
            DtData1.Columns.Add(new DataColumn("TransactionType", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Qty", typeof(string)));
            DtData1.Columns.Add(new DataColumn("DeviceID", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Date", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Time", typeof(string)));
            DtData1.Columns.Add(new DataColumn("DescriptionProcess", typeof(string)));
            DtData1.Columns.Add(new DataColumn("RetItemCode", typeof(string)));

            //FlxGrdINStock.Rows.Count = 3;
    
        }

        private void button2_Click(object sender, EventArgs e)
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
                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        ChangeRecord(StrAction);
                    }
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

     

        private void GrdOutStk_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            DataTable dt12 = new DataTable();
            //dt12 = BL.SelectInOutStockMovement("CheckOutvsIn", Convert.ToString(GrdOutStk.Rows[0].Cells[0].Value));
          

           
        }

        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {
           
           
        }

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }

        private void button1_Click(object sender, EventArgs e)
        {
          
            DtData2.Rows.Clear();
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {

        }

        private void FlxGrdINStock_Click(object sender, EventArgs e)
        {
     

        }

        private void FlxGrdINStock_AfterEdit(object sender, RowColEventArgs e)
        {
            
            DataTable dt11 = new DataTable();
            DataTable dtin = new DataTable();
            DataTable dtout = new DataTable();
            DataTable dtinout = new DataTable();
            DataTable dtdesc = new DataTable();
            string desc = "";
            FlxGrdINStock.Rows.Count = 3;
            FlxGrdINStock.Rows.Fixed = 2;
            FlxGrdINStock.Cols.Count = 12;
            FlxGrdINStock.Rows[0].TextAlign = TextAlignEnum.CenterCenter; 
            FlxGrdINStock.Rows[0].AllowMerging = true;
            //FlxGrdINStock.Rows[0].AllowMerging = true;
            //FlxGrdINStock.Cols[0].AllowEditing = false;
            //FlxGrdINStock.Cols[1].AllowEditing = false;
            FlxGrdINStock.Cols[2].AllowEditing = false;
            FlxGrdINStock.Cols[3].AllowEditing = false;
            FlxGrdINStock.Cols[4].AllowEditing = false;
            FlxGrdINStock.Cols[5].AllowEditing = false;
            FlxGrdINStock.Cols[6].AllowEditing = false;
            FlxGrdINStock.Cols[7].AllowEditing = false;
            FlxGrdINStock.Cols[8].AllowEditing = false;
            FlxGrdINStock.Cols[9].AllowEditing = false;
            FlxGrdINStock.Cols[10].AllowEditing = false;
            FlxGrdINStock.Cols[11].AllowEditing = false;
            FlxGrdINStock.AllowMerging = AllowMergingEnum.FixedOnly;
            //DataTable dtdesc = BL.SelectInOutStockMovement("getdesc", Convert.ToString(FlxGrdINStock[1, 1]), "");
            var description = "";
            //if (dtdesc.Rows.Count > 0)
            //{
            //     description = dtdesc.Rows[0]["DescriptionProcess"].ToString();
            //}
            dt11 = BL.SelectInOutStockMovement("Fill", Convert.ToString(FlxGrdINStock[2, 1]),description,"" );
           
           // }
            dtdesc = BL.SelectInOutStockMovement("process1", Convert.ToString(FlxGrdINStock[2, 1]), "","");
            if (dtdesc.Rows.Count > 0)
            {
                desc = dtdesc.Rows[0]["RetItemCode"].ToString();
            }
            string a = "";
            dtin = BL.SelectInOutStockMovement("inandout",  Convert.ToString(FlxGrdINStock[2, 1]),desc,"");
            var inout = "";
            if (dtin.Rows.Count > 0)
            {
                inout = dtin.Rows[0]["JobCardBarCodeNo"].ToString();
            }
            //else if (dtin.Rows.Count == 0)
            //{
            //    MessageBox.Show("JobCardBarCode  Processed ");
            //}

            //dtout = BL.SelectInOutStockMovement("Outprocess", Convert.ToString(FlxGrdINStock[1, 1]), description);
            dtinout = BL.SelectInOutStockMovement("process", Convert.ToString(FlxGrdINStock[2, 1]), inout,desc );
            if (dtinout.Rows.Count > 0)
            {
                 a = dtinout.Rows[0]["TransactionType"].ToString();
            }
            if ((dtinout.Rows.Count == 1) & a == "IN")
                {
                    FlxGrdINStock[2, 5] = "OUT";
                    FlxGrdINStock[2, 0] = 1;
                    FlxGrdINStock[2, 2] = dtinout.Rows[0]["ItemCode"].ToString();
                    FlxGrdINStock[2, 3] = dtinout.Rows[0]["ItemName"].ToString();
                    FlxGrdINStock[2, 4] = dtinout.Rows[0]["customerpartno"].ToString();

                    FlxGrdINStock[2, 6] = dtinout.Rows[0]["Qty"].ToString();
                    FlxGrdINStock[2, 7] = MdlAuto.SystemIP;
                    var entrydate = SW.SWDateNow();
                    var entrytime = entrydate.ToString("HH:mm");
                    FlxGrdINStock[2, 8] = entrydate.ToString("dd/MM/yyyy");
                    FlxGrdINStock[2, 9] = entrytime;
                    FlxGrdINStock[2, 10] = dtinout.Rows[0]["DescriptionProcess"].ToString();
                    FlxGrdINStock[2, 11] = dtinout.Rows[0]["RetItemCode"].ToString();

                }
                else if (dt11.Rows.Count > 0)
                {
                    FlxGrdINStock[2, 5] = "IN";
                    FlxGrdINStock[2, 0] = 1;
                    FlxGrdINStock[2, 2] = dt11.Rows[0]["ItemCode"].ToString();
                    FlxGrdINStock[2, 3] = dt11.Rows[0]["ItemName"].ToString();
                    FlxGrdINStock[2, 4] = dt11.Rows[0]["customerpartno"].ToString();

                    FlxGrdINStock[2, 6] = dt11.Rows[0]["Qty"].ToString();
                    FlxGrdINStock[2, 7] = MdlAuto.SystemIP;
                    var entrydate = SW.SWDateNow();
                    var entrytime = entrydate.ToString("HH:mm");
                    FlxGrdINStock[2, 8] = entrydate.ToString("dd/MM/yyyy");
                    FlxGrdINStock[2, 9] = entrytime;
                    FlxGrdINStock[2, 10] = dt11.Rows[0]["OperationName"].ToString();
                    FlxGrdINStock[2, 11] = dt11.Rows[0]["RetItemCode"].ToString();
                }
                else if (dtin.Rows.Count == 0 && dt11.Rows.Count == 0)
                {
                    MessageBox.Show("Production Entry Pending");
                    FlxGrdINStock[2, 1] = "";
                }
                else if (dtinout.Rows.Count == 2)
                {
                    MessageBox.Show("Already  Processed");
                    FlxGrdINStock[2, 1] = "";
                
                    FlxGrdINStock.Rows.Count = 2;
                    FlxGrdINStock.Rows.Count = 3;

                }
            else if (dt11.Rows.Count == 0)
            {
                MessageBox.Show("Production Entry Pending");
            }
                dtinout.Rows.Clear();
                dtin.Rows.Clear();
                dt11.Rows.Clear();
                FlxGrdINStock.AllowMerging = AllowMergingEnum.FixedOnly;

        }

        private void FlxGrdOutStk_AfterEdit(object sender, RowColEventArgs e)
        {
            //DataTable dt11 = new DataTable();
            //DataTable dtin = new DataTable();
         
            //DataTable dtinout = new DataTable();
            //FlxGrdINStock.Rows.Count = 2;
            //FlxGrdINStock.Rows.Fixed = 1;
            //FlxGrdINStock.Cols.Count = 12;
            //FlxGrdINStock.Rows[0].AllowMerging = true;
            ////FlxGrdINStock.Cols[0].AllowEditing = false;
            ////FlxGrdINStock.Cols[1].AllowEditing = false;
            //FlxGrdINStock.Cols[2].AllowEditing = false;
            //FlxGrdINStock.Cols[3].AllowEditing = false;
            //FlxGrdINStock.Cols[4].AllowEditing = false;
            //FlxGrdINStock.Cols[5].AllowEditing = false;
            //FlxGrdINStock.Cols[6].AllowEditing = false;
            //FlxGrdINStock.Cols[7].AllowEditing = false;
            //FlxGrdINStock.Cols[8].AllowEditing = false;
            //FlxGrdINStock.Cols[9].AllowEditing = false;
            //FlxGrdINStock.Cols[10].AllowEditing = false;
            //FlxGrdINStock.Cols[11].AllowEditing = false;
           
            //var description = "";

            //dt11 = BL.SelectInOutStockMovement("GridFill", Convert.ToString(FlxGrdINStock[1, 1]), description);
            //int r = FlxGrdINStock.Cols.Count;
            //if (dt.Rows.Count > 0)
            //{

            //    for (int i = 0; i < r; i++)
            //    {

            //        FlxGrdINStock[0, i] = "IN OUT STOCK MOVEMENT";

            //    }
            //}


            //dtin = BL.SelectInOutStockMovement("inandout", Convert.ToString(FlxGrdINStock[1, 1]), description);
            //var inout = "";
            //if (dtin.Rows.Count > 0)
            //{
            //    inout = dtin.Rows[0]["RetItemCode"].ToString();
            //}

            
            //dtinout = BL.SelectInOutStockMovement("process", Convert.ToString(FlxGrdINStock[1, 1]), inout);
           
            //if (dtinout.Rows.Count > 0)
            //{
            //    FlxGrdINStock[1, 5] = "OUT";
            //    FlxGrdINStock[1, 0] = 1;
            //    FlxGrdINStock[1, 2] = dtinout.Rows[0]["ItemCode"].ToString();
            //    FlxGrdINStock[1, 3] = dtinout.Rows[0]["ItemName"].ToString();
            //    FlxGrdINStock[1, 4] = dtinout.Rows[0]["customerpartno"].ToString();

            //    FlxGrdINStock[1, 6] = dtinout.Rows[0]["Qty"].ToString();
            //    FlxGrdINStock[1, 7] = MdlAuto.SystemIP;
            //    var entrydate = SW.SWDateNow();
            //    var entrytime = entrydate.ToString("HH:mm");
            //    FlxGrdINStock[1, 8] = entrydate.ToString("dd/MM/yyyy");
            //    FlxGrdINStock[1, 9] = entrytime;
            //    FlxGrdINStock[1, 10] = dtinout.Rows[0]["DescriptionProcess"].ToString();
            //    FlxGrdINStock[1, 11] = dtinout.Rows[0]["RetItemCode"].ToString();
            //}
            //else if (dt11.Rows.Count > 0)
            //{
            //    FlxGrdINStock[1, 5] = "IN";
            //    FlxGrdINStock[1, 0] = 1;
            //    FlxGrdINStock[1, 2] = dt11.Rows[0]["ItemCode"].ToString();
            //    FlxGrdINStock[1, 3] = dt11.Rows[0]["ItemName"].ToString();
            //    FlxGrdINStock[1, 4] = dt11.Rows[0]["customerpartno"].ToString();

            //    FlxGrdINStock[1, 6] = dt11.Rows[0]["Qty"].ToString();
            //    FlxGrdINStock[1, 7] = MdlAuto.SystemIP;
            //    var entrydate = SW.SWDateNow();
            //    var entrytime = entrydate.ToString("HH:mm");
            //    FlxGrdINStock[1, 8] = entrydate.ToString("dd/MM/yyyy");
            //    FlxGrdINStock[1, 9] = entrytime;
            //    FlxGrdINStock[1, 10] = dt11.Rows[0]["OperationName"].ToString();
            //    FlxGrdINStock[1, 11] = dt11.Rows[0]["RetItemCode"].ToString();
            //}
            //else if (dtin.Rows.Count == 0 && dt11.Rows.Count == 0)
            //{
            //    MessageBox.Show("JOBCARDBARCODE ALREADY EXISTS");
            //    FlxGrdINStock[1, 1] = "";
            //}
                



        }

        private void _btnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = FlxGrdINStock.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            FlxGrdINStock.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.FitToPage);
        }

        private void btnRefresh_Click(object sender, EventArgs e)
        {
            //FlxGrdINStock.Rows.Count = 1;
            FlxGrdINStock.Rows.Count = 3;
        }

        private void BtnExcelExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                FlxGrdINStock.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }
    }
}
