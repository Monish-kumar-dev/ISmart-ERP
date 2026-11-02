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
    public partial class Batch_Creation : Form
    {
        SWOTCommon SW = new SWOTCommon();
        int IncNo;
        Blayer BL = new Blayer();
        String StrAction, ErrorResult, StrSql;    
        public Batch_Creation()
        {
            InitializeComponent();
        }

        private void Batch_Creation_Load(object sender, EventArgs e)
        {
            textBox11.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            GrdGrnSumm.Cols.Count = 7;

            GrdGrnSumm[0, 0] = "Process";
            GrdGrnSumm[0, 1] = "GRN No";
            GrdGrnSumm[0, 2] = "GRN Qty";
            GrdGrnSumm[0, 3] = "DC No";
            GrdGrnSumm[0, 4] = "DC Qty";
            GrdGrnSumm[0, 5] = "Lot No";
            GrdGrnSumm[0, 6] = "Inc No";
            //GrdGrnSumm[0, 6] = "Process";
            //GrdGrnSumm[0, 7] = "GRN No";
            //GrdGrnSumm[0, 8] = "GRN Qty";
            //GrdGrnSumm[0, 9] = "DC No";
            //GrdGrnSumm[0, 10] = "DC Qty";
            //GrdGrnSumm[0, 11] = "Lot No";

            //GrdGrnSumm[0, 11] = "Lot No";

            //GrdGrnSumm1[0, 0] = "Acc Year";
            //GrdGrnSumm1[1, 0] = "Raw Material";
            //GrdGrnSumm1[2, 0] = "Forging";
            //GrdGrnSumm1[3, 0] = "Heat Treatment";
        }

        private void textBox8_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Batch_Creation");
                    FrmV.Show(this);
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

                    case "Location":
                   

                        SW.SWComSearch("select distinct a.LocationCode,a.LocationName from Tbl_Location a", "Location", "a.LocationCode", "a.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        break;

                    case "jobcard":

                        SW.SWComSearch("select distinct  a.jobcardno,a.itemcode,c.ItemName,a.JobCardQty from tbl_jobcard a inner join  tbl_batchprocessdt  b  on a.itemcode=b.itemcode inner join tbl_itemhd c on a.itemcode=b.itemcode and a.itemcode=c.itemcode where 1=1 ", "jobcard", "a.JobCardNo", "a.ItemCode", this, "where", "JobCard No", "Item Code", "Asc", "b.RetItemName", "Item Name", "a.quantity", "Quantity", "", "", "", "", "", "", "", 0, "");

                    //    SW.SWComSearch("select a.jobcardno,a.itemcode,b.RetItemName,a.quantity from prdpnd a inner join  tbl_flowprocessdt  b  on a.itemcode=b.retitemcode where 1=1 ", "jobcard", "a.JobCardNo", "a.ItemCode", this, "where", "JobCard No", "Item Code", "Asc", "b.RetItemName", "Item Name", "a.quantity", "Quantity", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Entry":


                        SW.SWComSearch("select entryno,entrydate from tbl_batchcreationhd where 1=1 ", "Entry", "entryno", "entrydate", this, "where", "Entry No", "Entry Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;


                    case "operation":


                        string itemcode = SW.SWGet_Name("itemcode", "tbl_jobcard", "jobcardno", textBox2.Text);

                        SW.SWComSearch("select a.RetItemCode,a.RetItemName from tbl_flowprocessdt a  where itemcode= '" + itemcode + "'  ", "operation", "a.RetItemCode", "a.RetItemName", this, "where", "RetItem Code", "RetItem Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        break;

                    case "operation1":


                        string itemcode1 = SW.SWGet_Name("itemcode", "tbl_jobcard", "jobcardno", textBox2.Text);

                        SW.SWComSearch("select a.RetItemCode,a.RetItemName from tbl_flowprocessdt a  where itemcode= '" + itemcode1 + "'  ", "operation1", "a.RetItemCode", "a.RetItemName", this, "where", "RetItem Code", "RetItem Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        break;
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
                    if (textBox8.Text != "")
                    {

                        textBox10.Text = MdlAuto.StrAccYearNew;
                        //string result = textBox10.Text.Substring(2, 3);
                        //string result1 = textBox10.Text.Substring(7, 2);
                        IncNo = SW.SWGetMaxCode("tbl_batchcreationhd", "IncNo", "", "AccYear", SW.AccountYear(), "");
                        textBox1.Text = "BC" + Convert.ToString(string.Format("{0:D5}", IncNo)); // +"/" + result + result1;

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

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "Location":
                        textBox8.Text=FrmView.listvar;

                            textBox9.Text=FrmView.ListSubVar;

                            CodeGen();

                        break;


                    case "Entry":

                        textBox18.Text = FrmView.listvar;

                        break;

                    case "jobcard":
                        textBox2.Text = FrmView.listvar;
                        textBox3.Text = FrmView.ListSubVar;
                        textBox4.Text = FrmView.ListSubVar1;
                        textBox7.Text = FrmView.ListSubVar2;

                  string ACCYEAR = MdlAuto.StrAccYear;

                  textBox5.Text = ACCYEAR.Substring(0, 4);


                        string result = textBox10.Text.Substring(2, 2);

                  textBox13.Text = result;

                        string MR =SW.SWGet_Name("ReqNo","jobcardpending","jobcardno",textBox2.Text);

                          string MI =SW.SWGet_Name("IssueNo","jobcardpending","jobcardno",textBox2.Text);

                          textBox6.Text = MR + "/" + MI;

                        string issueno=SW.SWGet_Name("IssueNo","Tbl_MatIssinn","jobcardno",FrmView.listvar);

                        if (issueno != "")
                        {


                            string issueno1 = SW.SWGet_Name("IssueNo", "Tbl_MatIssinn", "jobcardno", FrmView.listvar);

                            string MaterialCode = SW.SWGet_Name("MaterialCode", "Tbl_MatIssinn", "jobcardno", FrmView.listvar);

                            string grnno = SW.SWGet_Name("grnno", "tbl_itemstocktrans", "transno", issueno1);

                            string HeatNo = SW.SWGet_NameTwo("HeatNo", "TBL_SUPPINSPHD", "GRNNo", grnno, "itemcode", MaterialCode);

                            textBox12.Text = HeatNo;


                            DataTable dt = new DataTable();
                            DataTable dt1 = new DataTable();
                            dt = BL.SelectGRN(FrmView.listvar, "batchdc", textBox2.Text, "");

                            dt1 = BL.SelectGRN(FrmView.listvar, "batchdc1", textBox2.Text, "");


                            if (dt.Rows.Count > 0)
                            {
                                FlexGrdMonthSch1.DataSource = dt;

                            }

                            GrdGrnSumm.AutoSizeCols();


                            if (dt1.Rows.Count > 0)
                            {

                                for (int i = 1; i <= dt1.Rows.Count; i++)
                                {

                                    string accyr = SW.SWGet_Name("inc", "tbl_accounting", "accyear", textBox13.Text);

                                    string HeatNo1 = SW.SWGet_NameTwo("HEATINC", "TBL_SUPPINSPHD", "GRNNo", grnno, "itemcode", MaterialCode);


                                    c1FlexGrid1.Rows.Add();
                                    c1FlexGrid1[i, 1] = accyr;
                                    c1FlexGrid1[i, 2] = HeatNo1;

                                    textBox15.Text = HeatNo1;

                                    string Incno = SW.SWGet_Name("Incno", "BATCHFORHT2", "jobcardno", textBox2.Text);

                                    c1FlexGrid1[i, 3] = Incno;

                                    textBox16.Text = Incno;

                                    string Incno1 = SW.SWGet_Name("Incno", "BATCHFORHT1", "jobcardno", textBox2.Text);


                                    c1FlexGrid1[i, 4] = Incno1;

                                    c1FlexGrid1[i, 5] = Incno1;

                                    textBox17.Text = Incno1;
                                }
                            }

                            GrdGrnSumm.AutoSizeCols();

                
                        }

                        else
                        {
                            string issueno1 = SW.SWGet_NameTwo("DesMemoNo", "Tbl_SCDcIssue", "jobcardno", FrmView.listvar, "GroupCode", "Material");

                            string MaterialCode = SW.SWGet_Name("itemcode", "tbl_itemstocktrans", "transno", issueno1);

                            string grnno = SW.SWGet_Name("grnno", "tbl_itemstocktrans", "transno", issueno1);

                            string HeatNo = SW.SWGet_NameTwo("HeatNo", "TBL_SUPPINSPHD", "GRNNo", grnno, "itemcode", MaterialCode);

                            textBox12.Text = HeatNo;

             
                            DataTable dt = new DataTable();
                            DataTable dt1 = new DataTable();
                            dt = BL.SelectGRN(FrmView.listvar, "batchdc", textBox2.Text,"");

                           dt1 = BL.SelectGRN(FrmView.listvar, "batchdc1", textBox2.Text,"");
           

                            if (dt.Rows.Count > 0)
                            {
                                FlexGrdMonthSch1.DataSource = dt;
                             
                            }

                            GrdGrnSumm.AutoSizeCols();


                            if (dt1.Rows.Count > 0)
                            {

                                for (int i = 1; i <= dt1.Rows.Count; i++)
                                {

                                    string accyr = SW.SWGet_Name("inc", "tbl_accounting", "accyear", textBox13.Text);

                                    string HeatNo1 = SW.SWGet_NameTwo("HEATINC", "TBL_SUPPINSPHD", "GRNNo", grnno, "itemcode", MaterialCode);


                                    c1FlexGrid1.Rows.Add();
                                    c1FlexGrid1[i, 1] = accyr;
                                    c1FlexGrid1[i, 2] = HeatNo1;

                                    textBox15.Text = HeatNo1;

                                    string Incno =  SW.SWGet_Name("Incno", "BATCHFORHT2", "jobcardno", textBox2.Text);

                                    c1FlexGrid1[i, 3] = Incno;

                                    textBox16.Text = Incno;

                                    string Incno1 = SW.SWGet_Name("Incno", "BATCHFORHT1", "jobcardno", textBox2.Text);


                                    c1FlexGrid1[i, 4] = Incno1;

                                    c1FlexGrid1[i, 5] = Incno1;

                                    textBox17.Text = Incno1;
                                }
                            }

                            GrdGrnSumm.AutoSizeCols();

         
                        }
                        break;

                    case"operation":

                       // DataTable dt = new DataTable();

                //                 dt = BL.SelectGRN(FrmView.listvar,"batchdc",textBox2.Text);
                //if (dt.Rows.Count > 0)
                //{
                ////    int row = dt.Rows.Count;

                ////    for (int i = 0; i < row; i++)
                ////    {

                ////        int RowCount = FlexGrdMonthSch1.Rows.Count;
                ////        RowCount = FlexGrdMonthSch1.Rows.Count;
                ////        FlexGrdMonthSch1[RowCount - 1, 1] = dt.Rows[i]["retname"].ToString();
                ////        FlexGrdMonthSch1[RowCount - 1, 2] = dt.Rows[i]["grnno"].ToString();
                ////        FlexGrdMonthSch1[RowCount - 1, 3] = dt.Rows[i]["grnqty"].ToString();
                ////        FlexGrdMonthSch1[RowCount - 1, 4] = dt.Rows[i]["dc"].ToString();
                ////        FlexGrdMonthSch1[RowCount - 1, 5] = dt.Rows[i]["dcqty"].ToString();
                ////       FlexGrdMonthSch1[RowCount - 1, 6] = dt.Rows[i]["lotno"].ToString();



                ////   }


                //                                   int j = 0;
                //           for (int i = 1; i <= dt.Rows.Count; i++)
                //           {

                //             //  GrdGrnSumm.Rows.Add();
                //               GrdGrnSumm[i, 0] = dt.Rows[j]["retname"].ToString();
                //               GrdGrnSumm[i, 1] = dt.Rows[j]["grnno"].ToString();
                //               GrdGrnSumm[i, 2] = dt.Rows[j]["grnqty"].ToString();
                //               GrdGrnSumm[i, 3] = dt.Rows[j]["dc"].ToString();
                //               GrdGrnSumm[i, 4] = dt.Rows[j]["dcqty"].ToString();
                //               GrdGrnSumm[i, 5] = dt.Rows[j]["lotno"].ToString();
                //           }
                //           GrdGrnSumm.AutoSizeCols();

               //  GrdGrnSumm.Cols.Count = 21;
               // GrdGrnSumm.Rows.Count = 1;
               // DataTable dt = new DataTable();
               // DataTable dt1 = new DataTable();
               // dt = BL.SelectGRN(FrmView.listvar, "batchdc", textBox2.Text);

               //// dt1 = BL.SelectGRN(FrmView.listvar, "batchdc1", textBox2.Text);
               // if (dt.Rows.Count > 0)
               // {
               //     GrdGrnSumm.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
               //     GrdGrnSumm.Tree.Style = TreeStyleFlags.CompleteLeaf;
               //     GrdGrnSumm.Tree.Column = 0;
               //     GrdGrnSumm.Cols.Frozen = 4;
               //     //set merging, dragging and freezing permissions
               //     GrdGrnSumm.AllowMerging = AllowMergingEnum.Free;
               //     GrdGrnSumm.AllowDragging = AllowDraggingEnum.Both;
               //     GrdGrnSumm.AllowFreezing = AllowFreezingEnum.Both;

               //     GrdGrnSumm[0, 0] = "Heat Treatment";
               //     GrdGrnSumm[0, 1] = "Grn No";
               //     GrdGrnSumm[0, 2] = "Grn Qty";
               //     GrdGrnSumm[0, 3] = "DC No";
               //     GrdGrnSumm[0, 4] = "DC Qty";
               //     GrdGrnSumm[0, 5] = "Lot No";
               //     GrdGrnSumm[0, 6] = "Forging";
               //     GrdGrnSumm[0, 7] = "Grn No";
               //     GrdGrnSumm[0, 8] = "Grn Qty";
               //     GrdGrnSumm[0, 9] = "Dc No";
               //     GrdGrnSumm[0, 10] = "DC Qty";
               //     GrdGrnSumm[0, 11] = "Lot No";
               // }
                
               //            int j = 0;
               //            for (int i = 1; i <= dt.Rows.Count; i++)
               //            {

               //                GrdGrnSumm.Rows.Add();
               //                GrdGrnSumm[i, 0] = dt.Rows[j]["retname"].ToString();
               //                GrdGrnSumm[i, 1] = dt.Rows[j]["grnno"].ToString();
               //                GrdGrnSumm[i, 2] = dt.Rows[j]["grnqty"].ToString();
               //                GrdGrnSumm[i, 3] = dt.Rows[j]["dc"].ToString();
               //                GrdGrnSumm[i, 4] = dt.Rows[j]["dcqty"].ToString();
               //                GrdGrnSumm[i, 5] = dt.Rows[j]["lotno"].ToString();
               //                GrdGrnSumm[i, 6] = dt.Rows[j]["retname"].ToString();
               //                GrdGrnSumm[i, 7] = dt.Rows[j]["grnno"].ToString();
               //                GrdGrnSumm[i, 8] = dt.Rows[j]["grnqty"].ToString();
               //                GrdGrnSumm[i, 9] = dt.Rows[j]["dc"].ToString();
               //                GrdGrnSumm[i, 10] = dt.Rows[j]["dcqty"].ToString();
               //                GrdGrnSumm[i, 11] = dt.Rows[j]["lotno"].ToString();
                   //    }

                        break;


                    case "operation1":

                        //DataTable dt1 = new DataTable();

                        //dt1 = BL.SelectGRN(FrmView.listvar, "batchdc1", textBox2.Text);
                        //if (dt1.Rows.Count > 0)
                        //{
                        //    //    int row = dt1.Rows.Count;
                        //    //    int CurRow = FlexGrdMonthSch1.RowSel;
                        //    //    CurRow = FlexGrdMonthSch1.RowSel;
                        //    //    for (int i = 0; i < row; i++)
                        //    //    {

                        //    //        int RowCount = FlexGrdMonthSch1.Rows.Count;
                        //    //        RowCount = FlexGrdMonthSch1.Rows.Count;
                        //    //        FlexGrdMonthSch1.Rows.Add();
                        //    //      //  FlexGrdMonthSch1.Rows[7].isVisible = false;
                        //    //        FlexGrdMonthSch1[RowCount - 1, 9] = dt1.Rows[i]["grnno"].ToString();
                        //    //        FlexGrdMonthSch1[RowCount - 1, 10] = dt1.Rows[i]["grnqty"].ToString();
                        //    //        FlexGrdMonthSch1[RowCount - 1, 11] = dt1.Rows[i]["dc"].ToString();
                        //    //        FlexGrdMonthSch1[RowCount - 1, 12] = dt1.Rows[i]["dcqty"].ToString();
                        //    //        FlexGrdMonthSch1[RowCount - 1, 13] = dt1.Rows[i]["lotno"].ToString();

                        //    //     //   textBox13.Text=dt1.Rows[i]["retname"].ToString();
                        //    //        FlexGrdMonthSch1[RowCount - 1, 7] = dt1.Rows[i]["retname"].ToString();
                        //    //    }
                        //    //}





                        //    int j = 0;
                        //    for (int i = 1; i <= dt1.Rows.Count; i++)
                        //    {

                        //       // GrdGrnSumm.Rows.Add();
                        //        GrdGrnSumm[i, 6] = dt1.Rows[j]["retname"].ToString();
                        //        GrdGrnSumm[i, 7] = dt1.Rows[j]["grnno"].ToString();
                        //        GrdGrnSumm[i, 8] = dt1.Rows[j]["grnqty"].ToString();
                        //        GrdGrnSumm[i, 9] = dt1.Rows[j]["dc"].ToString();
                        //        GrdGrnSumm[i, 10] = dt1.Rows[j]["dcqty"].ToString();
                        //        GrdGrnSumm[i, 11] = dt1.Rows[j]["lotno"].ToString();
                        //    }
                        //    GrdGrnSumm.AutoSizeCols();
                      //  }
                        break;
                }
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                textBox11.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void textBox2_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("jobcard");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Batch_Creation");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void groupBox2_Enter(object sender, EventArgs e)
        {

        }

        private void GrdStockLedger_DoubleClick(object sender, EventArgs e)
        {

        }

        private void GrdGrnSumm1_DoubleClick(object sender, EventArgs e)
        {

        }

        private void dataGridView1_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void FlexGrdMonthSch1_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                int CurRow = FlexGrdMonthSch1.RowSel;
                if (FlexGrdMonthSch1.ColSel == 1)
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("operation");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Batch_Creation");
                        FrmV.Show(this);
                    }
                }


                else
               // else if (FlexGrdMonthSch1.ColSel == 8)
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("operation1");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Batch_Creation");
                        FrmV.Show(this);
                    }
                }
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void ChangeRecord(String StrAction)
        {
            try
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
                else if (StrAction == "Delete")
                {
                    StrFlagtype = "Delete";
                    InsertTable(StrFlagtype);
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }


        private void InsertTable(String Type)
        {
            if (StrAction == "Save")
            {
                CodeGen();
            }
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtData1 = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataTable DtAllocate1 = new DataTable();

            //string com = textBox8.Text + "/" + textBox1.Text + "/" + textBox10.Text;

            string com = textBox8.Text  + textBox1.Text + "/" + textBox10.Text;

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("entryno", typeof(string)));
            DtData.Columns.Add(new DataColumn("process", typeof(string)));  
            DtData.Columns.Add(new DataColumn("grnno", typeof(string)));
            DtData.Columns.Add(new DataColumn("grnqty", typeof(string)));
            DtData.Columns.Add(new DataColumn("dcno", typeof(string)));
            DtData.Columns.Add(new DataColumn("dcqty", typeof(string)));
            DtData.Columns.Add(new DataColumn("lotno", typeof(string)));
            DtData.Columns.Add(new DataColumn("process1", typeof(string)));
            DtData.Columns.Add(new DataColumn("grnno1", typeof(string)));
            DtData.Columns.Add(new DataColumn("grnqty1", typeof(string)));
            DtData.Columns.Add(new DataColumn("dcno1", typeof(string)));
             DtData.Columns.Add(new DataColumn("dcqty1", typeof(string)));
             DtData.Columns.Add(new DataColumn("lotno1", typeof(string)));
             DtData.Columns.Add(new DataColumn("incno", typeof(string)));
             DtData.Columns.Add(new DataColumn("SINo", typeof(string)));

             for (int i = 1; i < FlexGrdMonthSch1.Rows.Count; i++)
             {
                DRow = DtData.NewRow();
                DRow["entryno"]  = Convert.ToString(com);
                DRow["process"] = Convert.ToString(FlexGrdMonthSch1[i, 1]);
                DRow["grnno"] = Convert.ToString(FlexGrdMonthSch1[i, 2]);
                DRow["grnqty"] = Convert.ToString(FlexGrdMonthSch1[i, 3]);
                DRow["dcno"] = Convert.ToString(FlexGrdMonthSch1[i, 4]);
                DRow["dcqty"] = Convert.ToString(FlexGrdMonthSch1[i, 5]);
                DRow["lotno"] = Convert.ToString(FlexGrdMonthSch1[i, 6]);
                DRow["incno"] = Convert.ToString(FlexGrdMonthSch1[i, 7]);
                DRow["SINo"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }


             DataRow DRow1 = null;
             DtData1.Columns.Add(new DataColumn("entryno", typeof(string)));
             DtData1.Columns.Add(new DataColumn("accyrincno", typeof(string)));
             DtData1.Columns.Add(new DataColumn("rmincno", typeof(string)));
             DtData1.Columns.Add(new DataColumn("p1inc", typeof(string)));
             DtData1.Columns.Add(new DataColumn("p2inc", typeof(string)));
             DtData1.Columns.Add(new DataColumn("sino", typeof(string)));


             for (int i = 1; i < c1FlexGrid1.Rows.Count; i++)
             {
                 DRow1 = DtData1.NewRow();
                 DRow1["entryno"] = Convert.ToString(com);
                 DRow1["accyrincno"] = Convert.ToString(c1FlexGrid1[i, 1]);
                 DRow1["rmincno"] = Convert.ToString(c1FlexGrid1[i, 2]);
                 DRow1["p1inc"] = Convert.ToString(c1FlexGrid1[i, 3]);
                 DRow1["p2inc"] = Convert.ToString(c1FlexGrid1[i, 4]);
                 DRow1["sino"] = Convert.ToInt32(i + 1);

                 DtData1.Rows.Add(DRow1);
                 DtAllocate1 = DtData1;

             }

            int _intIncNo = (SW.SWGetMaxCode("tbl_batchcreationhd", "IncNo", "", "AccYear", SW.AccountYear(), ""));

            string accyr = SW.SWGet_Name("inc", "tbl_accounting", "accyear", textBox13.Text);

               DtInsert = BL.batchcreation(com.ToString(), textBox8.Text,textBox9.Text,textBox10.Text,textBox11.Text,textBox2.Text,textBox3.Text,textBox4.Text,textBox5.Text,textBox6.Text,textBox7.Text,textBox12.Text
              , accyr, textBox15.Text, textBox16.Text, textBox17.Text, DtAllocate, Type, Convert.ToString(_intIncNo), MdlAuto.StrUserName, DtAllocate1);

               ErrorResult = BL.checkErrorinDatatable(DtInsert);
               if (ErrorResult == "No Error" || ErrorResult == "No Records")
               {
                   MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                   textBox8.Clear();
                   textBox9.Clear();
                   textBox10.Clear();
                   textBox11.Clear();
                   textBox2.Clear();
                   textBox3.Clear();
                   textBox4.Clear();
                   textBox5.Clear();
                   textBox6.Clear();
                   textBox7.Clear();
                   textBox12.Clear();
                   textBox14.Clear();
                   textBox15.Clear();
                   textBox16.Clear();
                   textBox17.Clear();

                   FlexGrdMonthSch1.Clear();
                   //c1FlexGrid1.Clear();

                   //FlexGrdMonthSch1.Rows.Count = 1;
                   //FlexGrdMonthSch1.Rows.Count = 2;
                   c1FlexGrid1.Clear();
                
                   SW.SWCntrlsClear(this);
                   SW.SetFunctionalrights("Production", "Batch_Creation");
                   StrAction = "Save";
                   SW.SWFormButtonStatus(this, "Save");
               

            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            textBox9.Clear();
            textBox1.Clear();
            textBox10.Clear();
            textBox2.Clear();
            textBox11.Clear();
            textBox3.Clear();
            textBox4.Clear();
            textBox5.Clear();
            textBox6.Clear();
            textBox7.Clear();
            textBox12.Clear();
            FlexGrdMonthSch1.Rows.Fixed = 1;
            textBox8.Clear();
        }

        private void GrdGrnSumm_DoubleClick(object sender, EventArgs e)
        {

        }

        private void GrdGrnSumm_DoubleClick_1(object sender, EventArgs e)
        {
            try
            {
                int CurRow = FlexGrdMonthSch1.RowSel;
                if (GrdGrnSumm.ColSel == 0)
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("operation");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Batch_Creation");
                        FrmV.Show(this);
                    }
                }


                else
                // else if (FlexGrdMonthSch1.ColSel == 8)
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("operation1");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Batch_Creation");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void FillGrid()
        {
            try
            {
            
                DataTable Dt = new DataTable();
                Dt = BL.SelectGRN("", "Fill", "", "");


                GrdType.DataSource = Dt;

                SW.SWRowHeaderNo(GrdType);
                //if (Dt.Rows.Count > 0)
                //{
                //    GrdSFlowProcess.AutoGenerateColumns = false;
                //    GrdSFlowProcess.DataSource = Dt;
                //    SW.SWRowHeaderNo(GrdSFlowProcess);
                //}
                //else
                //{
                //    GrdSFlowProcess.DataSource = Dt;
                //    GrdSFlowProcess.Refresh();
                //}
                //for (int i = 0; i <= Dt.Rows.Count - 1; i++)
                //{
                //    dataGridView1.Rows.Add();
                //    dataGridView1.Rows[i].Cells[0].Value = Dt.Rows[i]["EntryNo"].ToString();
                //    dataGridView1.Rows[i].Cells[1].Value = Dt.Rows[i]["EntryDate"].ToString();
                //    dataGridView1.Rows[i].Cells[2].Value = Dt.Rows[i]["JobCardNo"].ToString();
                //    dataGridView1.Rows[i].Cells[3].Value = Dt.Rows[i]["PartNo"].ToString();

                //}

            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {

                if (tabControl1.SelectedTab.Text == "Edit")
                {

                    SW.SWCntrlsClear(this);
                  //  FlexGrdMonthSch1.Rows.Count = 1;
                    StrAction = "Save";
                    FillGrid();
                    StrAction = "Cancel";
                 //   ChkRev.Visible = false;
                  //  revfalse();
                    if (MdlAuto.ModuleName == "Production")
                    {
                        SW.SetFunctionalrights("Production", "Flow Process");
                    }

                    SW.SWFormButtonStatus(this, "Cancel");
                    SW.SWExecuteQuery("truncate table Tbl_SubassemblyTmp");
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        textBox11.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        SW.SWCntrlsClear(this);
                        FlexGrdMonthSch1.Rows.Count = 1;
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                    //    allow = "";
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

        private void textBox18_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Entry");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Batch_Creation");
            FrmV.Show(this);
        }

        private void textBox18_TextChanged(object sender, EventArgs e)
        {
            try
            {
                //if (textBox18.Text != "")
                //{
   
                //    DataTable Dt = new DataTable();


                //    Dt = BL.SelectGRN(FrmView.listvar, "get", textBox2.Text, textBox18.Text);

                //    //if (Dt.Rows.Count > 0)
                //    //{
                //    //    GrdSFlowProcess.AutoGenerateColumns = false;
                //    //    GrdSFlowProcess.DataSource = Dt;
                //    //    SW.SWRowHeaderNo(GrdSFlowProcess);
                //    //}
                //    //else
                //    //{
                //    //    GrdSFlowProcess.DataSource = Dt;
                //    //    GrdSFlowProcess.Refresh();
                //    //}

                //    for (int i = 0; i <= Dt.Rows.Count - 1; i++)
                //    {
                //        GrdSFlowProcess.Rows.Add();
                //        GrdSFlowProcess.Rows[i].Cells[0].Value = Dt.Rows[i]["EntryNo"].ToString();
                //        GrdSFlowProcess.Rows[i].Cells[1].Value = Dt.Rows[i]["EntryDate"].ToString();
                //        GrdSFlowProcess.Rows[i].Cells[2].Value = Dt.Rows[i]["JobCardNo"].ToString();
                //        GrdSFlowProcess.Rows[i].Cells[3].Value = Dt.Rows[i]["PartNo"].ToString();
                     
                //    }

              //  }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            DataTable Dt = new DataTable();


            Dt = BL.SelectGRN("", "get", "", textBox18.Text);

            GrdType.DataSource = Dt;

            SW.SWRowHeaderNo(GrdType);

        
        }


        public void DisplayDtTable(string Type, string PartCode)
        {
            try
            {
                DataTable DT = new DataTable();
                DT = BL.SelectGRN("", "SelectDt", "", PartCode);
                if (DT.Rows.Count > 0)
                {
                    FlexGrdMonthSch1.Clear();

                    for (int i = 0; i <= DT.Rows.Count - 1; i++)
                    {
                        FlexGrdMonthSch1.Rows.Add();
                        int Row1 = FlexGrdMonthSch1.Rows.Count;
                        FlexGrdMonthSch1[Row1 - 1, 1] = DT.Rows[i]["process"].ToString();
                        FlexGrdMonthSch1[Row1 - 1, 2] = DT.Rows[i]["grnno"].ToString();
                        FlexGrdMonthSch1[Row1 - 1, 3] = DT.Rows[i]["grnqty"].ToString();
                        FlexGrdMonthSch1[Row1 - 1, 4] = DT.Rows[i]["dc"].ToString();
                        FlexGrdMonthSch1[Row1 - 1, 5] = DT.Rows[i]["dcqty"].ToString();
                        FlexGrdMonthSch1[Row1 - 1, 6] = DT.Rows[i]["lotno"].ToString();
                        FlexGrdMonthSch1[Row1 - 1, 7] = DT.Rows[i]["Incno"].ToString();

                    }
                }
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        public void DisplayincTable(string Type, string PartCode)
        {
            try
            {
                DataTable DT = new DataTable();
                DT = BL.SelectGRN("", "Inc", "", PartCode);
                if (DT.Rows.Count > 0)
                {
                    c1FlexGrid1.Clear();

                    for (int i = 0; i <= DT.Rows.Count - 1; i++)
                    {
                        c1FlexGrid1.Rows.Add();
                        int Row1 = c1FlexGrid1.Rows.Count;
                        c1FlexGrid1[Row1 - 1, 1] = DT.Rows[i]["accyrincno"].ToString();
                        c1FlexGrid1[Row1 - 1, 2] = DT.Rows[i]["rmincno"].ToString();
                        c1FlexGrid1[Row1 - 1, 3] = DT.Rows[i]["p1inc"].ToString();
                        c1FlexGrid1[Row1 - 1, 4] = DT.Rows[i]["p2inc"].ToString();
                                 

                    }
                }
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayHeaderTable(String Type, String PartNo)
        {
            try
            {
                DataTable dtH = new DataTable();
                dtH = BL.SelectGRN("", "SelectHd", "", PartNo);
                if (dtH.Rows.Count > 0)
                {
                    textBox8.Text = dtH.Rows[0]["locationcode"].ToString();
                    textBox9.Text = dtH.Rows[0]["locationname"].ToString();
                    textBox1.Text = dtH.Rows[0]["entryno"].ToString();
                    textBox10.Text = dtH.Rows[0]["accyear"].ToString();

                    textBox11.Text = dtH.Rows[0]["entrydate"].ToString();
                    textBox2.Text = dtH.Rows[0]["jobcardno"].ToString();

                    textBox3.Text = dtH.Rows[0]["partno"].ToString();
                    textBox4.Text = dtH.Rows[0]["partname"].ToString();

                    textBox5.Text = dtH.Rows[0]["year"].ToString();
                    textBox6.Text = dtH.Rows[0]["mrmi"].ToString();
                    textBox7.Text = dtH.Rows[0]["qty"].ToString();
                    textBox12.Text = dtH.Rows[0]["rawmaterial"].ToString();
                   
                    //  txtCustRev.Text = RevNo.ToString();

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdType_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
             
                    if (GrdType.CurrentCell.ColumnIndex == 3)
                    {
                        //if (MdlAuto.ModuleName == "Production")
                        //{
                        //    SW.SetFunctionalrights("Production", "Flow Process");
                        //}

                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        //textBox1.Text = Convert.ToString(GrdType.CurrentRow.Cells[0].Value);
                       // txtpartname.Text = Convert.ToString(GrdType.CurrentRow.Cells[1].Value);

                    //    ChkRev.Visible = true;


                        DisplayHeaderTable("SelectHd", Convert.ToString(GrdType.CurrentRow.Cells[5].Value));
                        DisplayDtTable("SelectDt",Convert.ToString(GrdType.CurrentRow.Cells[5].Value));
                              DisplayincTable("SelectDt",Convert.ToString(GrdType.CurrentRow.Cells[5].Value));

                        tabControl1.SelectedTab = tabPage1;
                        GrdType.Focus();

                        SW.SWFormButtonStatus(this, "Update");

                    }
                    else if (GrdType.CurrentCell.ColumnIndex == 4)
                    {
                        if (MdlAuto.ModuleName == "Production")
                        {
                            SW.SetFunctionalrights("Production", "Flow Process");
                        }

                        //frmFlowProcess_Activated("", e);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }

                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            textBox1.Text = Convert.ToString(GrdType.CurrentRow.Cells[0].Value);
                            // txtpartname.Text = Convert.ToString(GrdType.CurrentRow.Cells[1].Value);

                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectGRN("", "SelectDt", "", Convert.ToString(GrdType.CurrentRow.Cells[5].Value));
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                //   TxtSpartCode.Clear();
                                FillGrid();
                                GrdType.Rows.Clear();
                                SW.SWCntrlsClear(this);
                                BtnSubmit.Text = "&Submit";
                                StrAction = "Save";
                            }
                            else
                            {
                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                            }
                        }
                            
                        
                    }
                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
    }
}
