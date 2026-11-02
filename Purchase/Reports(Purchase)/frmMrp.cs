using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using Microsoft.VisualBasic;
using System.Collections;
using System.Diagnostics;
using C1.Win.C1FlexGrid;
using System.Data.SqlClient;
using Excel = Microsoft.Office.Interop.Excel;
using System.Threading;

namespace SWOT_MFG
{
    public partial class FrmMRP : Form
    {
        SWOTCommon SW = new SWOTCommon();
        DbLayer db = new DbLayer();
        Blayer BL = new Blayer();

        System.Data.DataTable DtData1 = new System.Data.DataTable();
        System.Data.DataTable DtData2 = new System.Data.DataTable();
        System.Data.DataTable DtData3 = new System.Data.DataTable();
        System.Data.DataTable DtData4 = new System.Data.DataTable();
        System.Data.DataTable DtAllocate1 = new System.Data.DataTable();
        System.Data.DataTable DtAllocate2 = new System.Data.DataTable();
        System.Data.DataTable DtAllocate3 = new System.Data.DataTable();
        System.Data.DataTable DtAllocate4 = new System.Data.DataTable();
        

        String StrAction = "";
        int _intIncNo;
       
         
        DataSet ds = new DataSet();
        
        SqlCommand cmd;
        String StrFlagtype, ErrorResult;

        public FrmMRP()
        {
            InitializeComponent();

        }

        private void FrmMRP_Load(object sender, EventArgs e)
        {
            try
            {


                SW.SetFunctionalrights("Purchase", "Material Requirement Plan");
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                DtData1.Columns.Add(new DataColumn("MRPNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("GroupCode", typeof(string)));
                DtData1.Columns.Add(new DataColumn("GroupName", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData1.Columns.Add(new DataColumn("Uom", typeof(string)));
                DtData1.Columns.Add(new DataColumn("SchQuantity", typeof(string)));
                DtData1.Columns.Add(new DataColumn("PendingStock", typeof(string)));
                DtData1.Columns.Add(new DataColumn("MainStock", typeof(string)));
                DtData1.Columns.Add(new DataColumn("WIPStock", typeof(string)));
                DtData1.Columns.Add(new DataColumn("SCStock", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ReworkStk", typeof(string)));
                DtData1.Columns.Add(new DataColumn("RejectionStk", typeof(string)));
                DtData1.Columns.Add(new DataColumn("MinStock", typeof(string)));
                DtData1.Columns.Add(new DataColumn("GrnPnd", typeof(string)));
                DtData1.Columns.Add(new DataColumn("TobeProduce", typeof(string)));
                DtData1.Columns.Add(new DataColumn("SINO", typeof(int)));


                DtData2.Columns.Add(new DataColumn("MRPNo", typeof(string)));
                DtData2.Columns.Add(new DataColumn("GroupCode", typeof(string)));
                DtData2.Columns.Add(new DataColumn("GroupName", typeof(string)));
                DtData2.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData2.Columns.Add(new DataColumn("Uom", typeof(string)));
                DtData2.Columns.Add(new DataColumn("SchQuantity", typeof(string)));
                DtData2.Columns.Add(new DataColumn("PendingStock", typeof(string)));
                DtData2.Columns.Add(new DataColumn("MainStock", typeof(string)));
                DtData2.Columns.Add(new DataColumn("WIPStock", typeof(string)));
                DtData2.Columns.Add(new DataColumn("SCStock", typeof(string)));
                DtData2.Columns.Add(new DataColumn("MinStock", typeof(string)));
                DtData2.Columns.Add(new DataColumn("GrnPnd", typeof(string)));
                DtData2.Columns.Add(new DataColumn("TobeProduce", typeof(string)));
                DtData2.Columns.Add(new DataColumn("SINO", typeof(int)));


                DtData3.Columns.Add(new DataColumn("MRPNo", typeof(string)));
                DtData3.Columns.Add(new DataColumn("GroupCode", typeof(string)));
                DtData3.Columns.Add(new DataColumn("GroupName", typeof(string)));
                DtData3.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData3.Columns.Add(new DataColumn("Uom", typeof(string)));
                DtData3.Columns.Add(new DataColumn("SchQuantity", typeof(string)));
                DtData3.Columns.Add(new DataColumn("PendingStock", typeof(string)));
                DtData3.Columns.Add(new DataColumn("MainStock", typeof(string)));
                DtData3.Columns.Add(new DataColumn("WIPStock", typeof(string)));
                DtData3.Columns.Add(new DataColumn("SCStock", typeof(string)));
                DtData3.Columns.Add(new DataColumn("ReworkStk", typeof(string)));   
                DtData3.Columns.Add(new DataColumn("RejectionStk", typeof(string)));                                                
                DtData3.Columns.Add(new DataColumn("MinStock", typeof(string)));
                DtData3.Columns.Add(new DataColumn("GrnPnd", typeof(string)));
                DtData3.Columns.Add(new DataColumn("TobePurchase", typeof(string)));
                DtData3.Columns.Add(new DataColumn("SINO", typeof(int)));

                BtnProcess.Visible = true;

                TxtLocationCode.Focus();

                SW.SWFormColor(this);
                SW.SWGridColor(GrdType);
                SW.SWRowHeaderNo(GrdType);
                SW.SWGridColor(GrdType);
                SW.SWRowHeaderNo(GrdTenSchedule);
                SW.SWGridColor(GrdTenSchedule);
                CmdSchType.Text = "Customer Schedule";
                PnlSchedule.Visible = false;

              
 
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void ChangeRecord(String StrAction)
        {
            try
            {
               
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
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void FrmMRP_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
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
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmMRP_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                e.Cancel = true;
                SW.SetFunctionalrights("Purchase", "Material Requirement Plan");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        protected void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                _intIncNo = SW.SWGetMaxCode("Tbl_MRPHd", "IncNo", "", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, "");
                TxtMRPNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                TxtMRPDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                BtnProcess.Visible = true;
            }
        }

        private void DeleteTable()
        {
            String com = TxtMRPNo.Text + "/" + TxtAccYear.Text;
            SqlConnection con;
            con = SW.SwotConnection();
            con.Open();
            cmd = new SqlCommand("USPS_MRP", con);
            cmd.CommandType = CommandType.StoredProcedure;
            cmd.Parameters.AddWithValue("@Type", "Delete");
            cmd.Parameters.AddWithValue("@MRPNo", com.ToString());
            SqlDataReader TheReader = cmd.ExecuteReader();
            TheReader.Close();
            con.Close();
        }

        private void InsertTable(String Type)
        {

            System.Data.DataTable DtInsert = new System.Data.DataTable();

            String com = TxtLocationCode.Text + TxtMRPNo.Text + "/" + TxtAccYear.Text;

            DataRow DRow1 = null;
            DataRow DRow2 = null;
            DataRow DRow3 = null;
           
            DtData1.Rows.Clear();
            DtData2.Rows.Clear();
            DtData3.Rows.Clear();



            for (int i = 1; i < GrdAssembly.Rows.Count ; i++)
            {
                DRow1 = DtData1.NewRow();
                DRow1["MRPNo"] = Convert.ToString(com);
                DRow1["GroupCode"] = Convert.ToString(GrdAssembly[i, 1]);
                DRow1["GroupName"] = Convert.ToString(GrdAssembly[i, 2]);
                DRow1["ItemCode"] = Convert.ToString(GrdAssembly[i, 3]);
                DRow1["Uom"] = Convert.ToString(GrdAssembly[i, 5]);
                DRow1["SchQuantity"] = Convert.ToString(GrdAssembly[i, 6]);
                DRow1["PendingStock"] = Convert.ToString(GrdAssembly[i, 7]);
                DRow1["MainStock"] = Convert.ToString(GrdAssembly[i, 8]);
                DRow1["WIPStock"] = Convert.ToString(GrdAssembly[i, 9]);
                DRow1["SCStock"] = Convert.ToString(GrdAssembly[i, 10]);
                DRow1["ReworkStk"] = Convert.ToString(GrdAssembly[i, 11]);
                DRow1["RejectionStk"] = Convert.ToString(GrdAssembly[i, 12]);
                DRow1["MinStock"] = Convert.ToString(GrdAssembly[i, 13]);
                DRow1["GrnPnd"] = Convert.ToString(GrdAssembly[i, 14]);
                DRow1["TobeProduce"] = Convert.ToString(GrdAssembly[i, 15]);
                DRow1["SINO"] = Convert.ToInt32(i + 1);
                DtData1.Rows.Add(DRow1);
            }
            DtAllocate1 = DtData1;
          
            for (int i = 1; i < GrdSubAssy.Rows.Count ; i++)
            {
                DRow2 = DtData2.NewRow();
                DRow2["MRPNo"] = Convert.ToString(com);
                DRow2["GroupCode"] = Convert.ToString(GrdSubAssy[i, 1]);
                DRow2["GroupName"] = Convert.ToString(GrdSubAssy[i, 2]);
                DRow2["ItemCode"] = Convert.ToString(GrdSubAssy[i, 3]);
                DRow2["Uom"] = Convert.ToString(GrdSubAssy[i, 6]);
                DRow2["SchQuantity"] = Convert.ToString(GrdSubAssy[i, 7]);
                DRow2["PendingStock"] = Convert.ToString(GrdSubAssy[i, 8]);
                DRow2["MainStock"] = Convert.ToString(GrdSubAssy[i, 9]);
                DRow2["WIPStock"] = Convert.ToString(GrdSubAssy[i, 10]);
                DRow2["SCStock"] = Convert.ToString(GrdSubAssy[i, 11]);
                DRow2["MinStock"] = Convert.ToString(GrdSubAssy[i, 12]);
                DRow2["GrnPnd"] = Convert.ToString(GrdSubAssy[i, 13]);
                DRow2["TobeProduce"] = Convert.ToString(GrdSubAssy[i, 14]);
                DRow2["SINO"] = Convert.ToInt32(i + 1);
                DtData2.Rows.Add(DRow2);
            }
            DtAllocate2 = DtData2;

            for (int i = 1; i < GrdMaterial.Rows.Count; i++)
            {
                DRow3 = DtData3.NewRow();
                DRow3["MRPNo"] = Convert.ToString(com);
                DRow3["GroupCode"] = Convert.ToString(GrdMaterial[i, 1]);
                DRow3["GroupName"] = Convert.ToString(GrdMaterial[i, 2]);
                DRow3["ItemCode"] = Convert.ToString(GrdMaterial[i, 3]);
                DRow3["Uom"] = Convert.ToString(GrdMaterial[i, 6]);
                DRow3["SchQuantity"] = Convert.ToString(GrdMaterial[i, 7]);
                DRow3["PendingStock"] = Convert.ToString(GrdMaterial[i, 8]);
                DRow3["MainStock"] = Convert.ToString(GrdMaterial[i, 9]);
                DRow3["WIPStock"] = Convert.ToString(GrdMaterial[i, 10]);
                DRow3["SCStock"] = Convert.ToString(GrdMaterial[i, 11]);
                DRow3["ReworkStk"] = Convert.ToString(GrdMaterial[i,12]);
                DRow3["RejectionStk"] = Convert.ToString(GrdMaterial[i, 13]);
                DRow3["MinStock"] = Convert.ToString(GrdMaterial[i,14]);
                DRow3["GrnPnd"] = Convert.ToString(GrdMaterial[i, 15]);
                DRow3["TobePurchase"] = Convert.ToString(GrdMaterial[i, 16]);
                DRow3["SINO"] = Convert.ToInt32(i + 1);
                DtData3.Rows.Add(DRow3);
            }
            DtAllocate3 = DtData3;


            DtInsert = BL.MRP(com.ToString(),TxtMRPDate.Text, _intIncNo,TxtAccYear.Text, "","",Type,
            SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), TxtLocationCode.Text,"",txtRemarks.Text, DtAllocate1, DtAllocate2,
            DtAllocate3,Cmbmonth.Text,TxtYear.Text,CmdSchType.Text);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("MRP No" + " " + Convert.ToString(TxtMRPNo.Text) + " " + "" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData1.Rows.Clear();
                DtData2.Rows.Clear();
                DtData3.Rows.Clear();
                GrdTenSchedule.Rows.Clear();

                GrdAssembly.DataSource = DtData1;
                GrdSubAssy.DataSource = DtData2;
                GrdMaterial.DataSource = DtData3;


                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Purchase", "Material Requirement Plan");
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtLocationCode.Focus();
                CmdSchType.Text = "Customer Schedule";
                PnlSchedule.Visible = false;
                TxtYear.Enabled = true;
                Cmbmonth.Enabled = true;
                Cmbmonth.SelectedIndex = -1;
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }



        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Location":

                        if ((Convert.ToString(MdlAuto.StrUserName).ToUpper()) == "SWOT" || (Convert.ToString(MdlAuto.StrUserName).ToUpper()) == "ADMIN")
                        {
                            SW.SWComSearch("select distinct LocationCode,LocationName,StateName from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "ASC", "StateName", "State Name", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            String StrSql = "SELECT distinct A.LocationCode , B.LocationName,B.StateName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '" + MdlAuto.StrUserName + "'";
                            SW.SWComSearch(StrSql, "Location", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "ASC", "B.StateName", "State Name", "", "", "", "", "", "", "", "", "", 0, "");
                        }

                        break;



                    case "MRPSelect":
                        SW.SWComSearch("select distinct JcNo,FromDate,ToDate from Tbl_JcCalendar  where  AccYear='" + MdlAuto.StrAccYear + "' and JCNo not in (select distinct  JCNo  from Tbl_MRPHd where AccYear='" + TxtAccYear.Text + "') ", "JC", "JcNo", "FromDate", this, "where", "JC No", "From Date", "Asc", "ToDate", "To Date", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "JC":
                        SW.SWComSearch("select distinct JcNo,FromDate,ToDate from Tbl_JcCalendar  where JCNo not in (select distinct  JCNo  from Tbl_MRPHd where AccYear='"+ TxtAccYear.Text+"') and  accyear='"+ MdlAuto.StrAccYear +"'  ", "JC", "JcNo", "FromDate", this, "where", "JC No", "From Date", "Asc", "ToDate", "To Date", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Item":
                        SW.SWComSearch("select ItemCode,ItemName,UOM  from Tbl_ItemHd where ItemCode in(select ItemCode  from Tbl_BOMHd)", "Item", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Asc", "Uom", "Uom", "", "", "", "", "", "", "", "", "", 0, "");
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
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        PnlSchedule.Visible = false;
                        TxtJCNo.Focus();
                        break;

                    case "JC":
                        TxtJCNo.Text = FrmView.listvar;
                        TxtFromDate.Text = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                        TxtToDate.Text = Convert.ToDateTime(FrmView.ListSubVar1).ToString("dd/MM/yyyy");

                        DtData1.Rows.Clear();
                        DtData2.Rows.Clear();
                        DtData3.Rows.Clear();
                                            
                        GrdAssembly.DataSource = DtData1;
                        GrdSubAssy.DataSource = DtData2;
                        GrdMaterial.DataSource = DtData3;

                        break;



                    case "Item":
                        int RowCount = GrdTenSchedule.RowCount;
                        if ((GrdTenSchedule.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReapted(GrdTenSchedule, FrmView.listvar, 0))
                            {
                                RowCount = GrdTenSchedule.RowCount;
                                GrdTenSchedule.Rows.Add();
                                GrdTenSchedule.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                                GrdTenSchedule.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                                GrdTenSchedule.Rows[RowCount - 1].Cells[2].Selected = true;
                                GrdTenSchedule.CurrentCell = GrdTenSchedule.Rows[RowCount - 1].Cells[2];
                            }
                            else
                            {
                                MessageBox.Show("Item No Already Exists", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReapted(GrdTenSchedule, FrmView.listvar, 0))
                            {
                                GrdTenSchedule.CurrentRow.Cells[0].Value = FrmView.listvar;
                                GrdTenSchedule.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                                GrdTenSchedule.CurrentRow.Cells[2].Selected = true;
                                GrdTenSchedule.CurrentCell = GrdTenSchedule.CurrentRow.Cells[2];
                            }
                            else
                            {
                                MessageBox.Show("Item No Already Exists", SW.strCompanyName);
                            }
                        }
                        break;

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

                System.Data.DataTable Dt = new System.Data.DataTable();
                Dt = BL.SelectMRP("", "", "",TxtLocationCode.Text, "Fill", 0,"","");
                int row = Dt.Rows.Count;
                GrdType.Rows.Clear();
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        GrdType.Rows.Add();
                        GrdType.Rows[i].Cells[0].Value = Dt.Rows[i]["MRPNo"].ToString();
                        GrdType.Rows[i].Cells[1].Value = Convert.ToDateTime(Dt.Rows[i]["MRPDate"]).ToString("dd/MM/yyyy");
                        GrdType.Rows[i].Cells[2].Value = Dt.Rows[i]["JCNo"].ToString();
                    }
                }
                SW.SWRowHeaderNo(GrdType);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }



        private void TxtAccYear_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAccYear_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMRPDate_Enter(object sender, EventArgs e)
        {
            try
            {

                SW.VisibleF1Hlp(LblS2, LblDate, 0);
                LblDate.Visible = true;

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMRPDate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtMRPDate);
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

        private void TxtMRPDate_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtMRPDate.Text != "")
                {
                    if (TxtMRPDate.Text.Length < 10)
                    {
                        SW.IsDate(TxtMRPDate.Text);
                        TxtMRPDate.Clear();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
             
        }

        private void CboMonth_KeyDown(object sender, KeyEventArgs e)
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CboMonth_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtYear_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (StrAction == "Edit" || StrAction == "UPDATE" || StrAction == "DELETE" || StrAction == "View")
                {
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }




        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {

                #region OldCode

                //GrdAssembly.Cols.Count = 11;
                //GrdAssembly.Rows.Count = 1;
                //GrdAssembly[0, 1] = "Type Code";
                //GrdAssembly[0, 2] = "Type Name";
                //GrdAssembly[0, 3] = "Item Code";
                //GrdAssembly[0, 4] = "Item Name";
                //GrdAssembly[0, 5] = "Schedule Qty";
                //GrdAssembly[0, 6] = "Finished Stock";
                //GrdAssembly[0, 7] = "WIP Stock";
                //GrdAssembly[0, 8] = "Subcontractor Stock";
                //GrdAssembly[0, 9] = "Min Stock";
                //GrdAssembly[0, 10] = "To Be Produce";

                //DataTable Dt = new DataTable();
                //Dt = BL.SelectMRP("", TxtFromDate.Text, TxtToDate.Text, TxtLocationCode.Text, "Schedule", Convert.ToDouble(TxtJCNo.Text));
                //if (Dt.Rows.Count > 0)
                //{
                //    for (int i = 1; i <= Dt.Rows.Count; i++)
                //    {
                //        GrdAssembly.Rows.Add();
                //        GrdAssembly[i, 1] = Dt.Rows[i - 1]["MainGroup"].ToString();
                //        GrdAssembly[i, 2] = SW.SWGet_Name("MainGroupName", "Tbl_MainGroup", "MainGroupCode", Dt.Rows[i - 1]["MainGroup"].ToString());
                //        GrdAssembly[i, 3] = Dt.Rows[i - 1]["ItemCode"].ToString();
                //        GrdAssembly[i, 4] = Dt.Rows[i - 1]["ItemName"].ToString();
                //        GrdAssembly[i, 5] = Dt.Rows[i - 1]["Quantity"].ToString();
                //        GrdAssembly[i, 6] = "0";
                //        GrdAssembly[i, 7] = "0";
                //        GrdAssembly[i, 8] = "0";
                //        GrdAssembly[i, 9] = "0";
                //        GrdAssembly[i, 10] = "0";
                //    }
                //}
                //SW.SWRowHeaderNocomp(GrdAssembly);
                //GrdAssembly.AutoSizeCols();


                #endregion

                DataTable DtProcess = new DataTable();
                DataTable DtFG = new DataTable();
                DataTable DtSFG = new DataTable();
                DataTable DtCom = new DataTable();
                DataTable DtGrade = new DataTable();
                DataTable DtMinStq = new DataTable();

                if (TxtLocationCode.Text == "")
                {
                    MessageBox.Show("Location Should Be Must", SW.strCompanyName);
                    return;
                }
                if (Cmbmonth.Text == "")
                {
                    MessageBox.Show("Schedule Month Should Be Must", SW.strCompanyName);
                    return;
                }
                if (TxtYear.Text == "")
                {
                    MessageBox.Show("Schedule Year Should Be Must", SW.strCompanyName);
                    return;
                }
                this.GrdStandard.Clear(C1.Win.C1FlexGrid.ClearFlags.Style);
                this.GrdAssembly.Clear(C1.Win.C1FlexGrid.ClearFlags.Style);
                this.GrdSubAssy.Clear(C1.Win.C1FlexGrid.ClearFlags.Style);
                this.GrdMaterial.Clear(C1.Win.C1FlexGrid.ClearFlags.Style);
                DtData1.Rows.Clear();
                DtData2.Rows.Clear();
                DtData3.Rows.Clear();
                DtData4.Rows.Clear();
                GrdAssembly.DataSource = DtData1;
                GrdSubAssy.DataSource = DtData2;
                GrdMaterial.DataSource = DtData3;
                GrdStandard.DataSource = DtData4;

                DataTable DtTenSch = new DataTable();
                DataTable DtTenSch2 = new DataTable();

                DataRow DRow = null;
                DtTenSch.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtTenSch.Columns.Add(new DataColumn("SchQty", typeof(string)));


                DtTenSch.Rows.Clear();

                for (int i = 0; i < GrdTenSchedule.RowCount - 1; i++)
                {
                    DRow = DtTenSch.NewRow();
                    DRow["ItemCode"] = Convert.ToString(GrdTenSchedule.Rows[i].Cells[0].Value);
                    DRow["SchQty"] = Convert.ToString(GrdTenSchedule.Rows[i].Cells[2].Value);
                    DtTenSch.Rows.Add(DRow);
                    DtTenSch2=DtTenSch;
                }

                if (TxtJCNo.Text == "") TxtJCNo.Text = "0.0";

                String MrpMinstq = SW.SWGet_Name("MRPMinstq", "Tbl_PurchaseSettingScreen", "1", "1");
                if (MrpMinstq == "Yes")
                {
                    DtMinStq = BL.SelectMRPDetailsNew(TxtLocationCode.Text + "" + TxtMRPNo.Text + "/" + TxtAccYear.Text, TxtYear.Text, "", TxtLocationCode.Text, "Mrp", Cmbmonth.Text, CmdSchType.Text, DtTenSch2);
                }
                
                
                DtProcess = BL.SelectMRPDetails(TxtLocationCode.Text + "" + TxtMRPNo.Text + "/" + TxtAccYear.Text, TxtYear.Text, "", TxtLocationCode.Text, "Mrp", Cmbmonth.Text, CmdSchType.Text, DtTenSch2);
                

                 C1.Win.C1FlexGrid.CellStyle cc1 = this.GrdStandard.Styles.Add("ColumnColor1");
                  cc1.BackColor = Color.Tomato;
                  C1.Win.C1FlexGrid.CellStyle cc2 = this.GrdAssembly.Styles.Add("ColumnColor1");
                  cc2.BackColor = Color.Tomato;
                  C1.Win.C1FlexGrid.CellStyle cc3 = this.GrdSubAssy.Styles.Add("ColumnColor1");
                  cc3.BackColor = Color.Tomato;
                  C1.Win.C1FlexGrid.CellStyle cc4 = this.GrdMaterial.Styles.Add("ColumnColor1");
                  cc4.BackColor = Color.Tomato;

                  if (CmdSchType.Text == "Customer Schedule")
                  {
                      DtFG = BL.SelectMRP(TxtLocationCode.Text + "" + TxtMRPNo.Text + "/" + TxtAccYear.Text, TxtFromDate.Text, TxtToDate.Text, TxtLocationCode.Text, "SelectFG", Convert.ToDouble(TxtJCNo.Text), Cmbmonth.Text, TxtYear.Text);
                  }
                  else
                  {
                      DtFG = BL.SelectMRP(TxtLocationCode.Text + "" + TxtMRPNo.Text + "/" + TxtAccYear.Text, TxtFromDate.Text, TxtToDate.Text, TxtLocationCode.Text, "SelectFGTen", Convert.ToDouble(TxtJCNo.Text), Cmbmonth.Text, TxtYear.Text);
                  }

                GrdAssembly.DataSource = DtFG;
                SW.SWRowHeaderNocomp(GrdAssembly);
                GrdAssembly.AutoSizeCols();

                DtSFG = BL.SelectMRP(TxtLocationCode.Text + "" + TxtMRPNo.Text + "/" + TxtAccYear.Text, TxtFromDate.Text, TxtToDate.Text, TxtLocationCode.Text, "SelectSFG", Convert.ToDouble(TxtJCNo.Text),Cmbmonth.Text, TxtYear.Text);
                GrdSubAssy.DataSource = DtSFG;
                SW.SWRowHeaderNocomp(GrdSubAssy);
                GrdSubAssy.AutoSizeCols();
                if (MrpMinstq == "Yes")
                {
                    DtCom = BL.SelectMRP(TxtLocationCode.Text + "" + TxtMRPNo.Text + "/" + TxtAccYear.Text, TxtFromDate.Text, TxtToDate.Text, TxtLocationCode.Text, "SelectCOM1", Convert.ToDouble(TxtJCNo.Text), Cmbmonth.Text, TxtYear.Text);
                }
                else
                {
                    DtCom = BL.SelectMRP(TxtLocationCode.Text + "" + TxtMRPNo.Text + "/" + TxtAccYear.Text, TxtFromDate.Text, TxtToDate.Text, TxtLocationCode.Text, "SelectCOM", Convert.ToDouble(TxtJCNo.Text), Cmbmonth.Text, TxtYear.Text);
                }
                GrdMaterial.DataSource = DtCom;
                SW.SWRowHeaderNocomp(GrdMaterial);
                GrdMaterial.AutoSizeCols();

                DtGrade = BL.SelectMRP(TxtLocationCode.Text + "" + TxtMRPNo.Text + "/" + TxtAccYear.Text, Convert.ToString(Cmbmonth.SelectedIndex + 1), TxtYear.Text, TxtLocationCode.Text, "SelectGrade", Convert.ToDouble(TxtJCNo.Text),Cmbmonth.Text, TxtYear.Text);
                GrdStandard.DataSource = DtGrade;

                GrdStandard.Cols[1].Width = 200;
                GrdStandard.Cols[2].Width = 200;
                GrdStandard.Cols[3].Width = 200;
                GrdStandard.Cols[4].Width = 200;
                GrdStandard.Cols[5].Width = 200;
                this.GrdStandard.Rows[GrdStandard.Rows.Count - 1].Style = this.GrdStandard.Styles["ColumnColor1"];
                this.GrdAssembly.Rows[GrdAssembly.Rows.Count - 1].Style = this.GrdAssembly.Styles["ColumnColor1"];
                this.GrdSubAssy.Rows[GrdSubAssy.Rows.Count - 1].Style = this.GrdSubAssy.Styles["ColumnColor1"];
                this.GrdMaterial.Rows[GrdMaterial.Rows.Count - 1].Style = this.GrdMaterial.Styles["ColumnColor1"];
                SW.SWRowHeaderNocomp(GrdStandard);
                //GrdStandard.AutoSizeCols();

                if (CmdSchType.Text !="")
                {

                    DtCom = BL.SelectMRP(TxtLocationCode.Text + "" + TxtMRPNo.Text + "/" + TxtAccYear.Text, TxtFromDate.Text, TxtToDate.Text, TxtLocationCode.Text, "SelectTentative", Convert.ToDouble(TxtJCNo.Text),Cmbmonth.Text, TxtYear.Text);
                    GrdTenMaterial.DataSource = DtCom;
                    SW.SWRowHeaderNocomp(GrdTenMaterial);
                    GrdTenMaterial.AutoSizeCols();
                }


                GrdAssembly.AllowEditing = false;
                GrdSubAssy.AllowEditing = false;
                GrdMaterial.AllowEditing = false;
                GrdStandard.AllowEditing = false;
                
                MessageBox.Show("Process Completed", SW.strCompanyName);

            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }



        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
             
        }

        private void DTP3_ValueChanged(object sender, EventArgs e)
        {
            
        }

        private void TxtFromDate_Enter(object sender, EventArgs e)
        {
            try
            {

                SW.VisibleF1Hlp(LblS2, LblDate, 0);
                LblDate.Visible = true;

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFromDate_Leave(object sender, EventArgs e)
        {
            try
            {
               
                if (TxtFromDate.Text != "")
                {
                    if (TxtFromDate.Text.Length < 10)
                    {
                        SW.IsDate(TxtFromDate.Text);
                        TxtFromDate.Clear();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFromDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    int keyascii = 0;
            //    keyascii = Convert.ToInt32(e.KeyChar);
            //    if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
            //    {
            //        if (SW.SWDateChar(keyascii) != 0)
            //        {
            //            e.Handled = true;
            //            SW.SWDate(keyascii, TxtMRPDate);
            //        }
            //        else
            //        {
            //            e.Handled = false;
            //        }
            //    }
            //    else
            //    {
            //        e.Handled = true;
            //    }
            //}

            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}


            e.Handled = true;
        }

        private void TxtToDate_Enter(object sender, EventArgs e)
        {
            
        }

        private void TxtToDate_Leave(object sender, EventArgs e)
        {
            try
            {
                 
                if (TxtToDate.Text != "")
                {
                    if (TxtToDate.Text.Length < 10)
                    {
                        SW.IsDate(TxtToDate.Text);
                        TxtToDate.Clear();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtToDate_KeyPress(object sender, KeyPressEventArgs e)
        {
                    //try
                    //{
                    //    int keyascii = 0;
                    //    keyascii = Convert.ToInt32(e.KeyChar);
                    //    if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                    //    {
                    //        if (SW.SWDateChar(keyascii) != 0)
                    //        {
                    //            e.Handled = true;
                    //            SW.SWDate(keyascii, TxtMRPDate);
                    //        }
                    //        else
                    //        {
                    //            e.Handled = false;
                    //        }
                    //    }
                    //    else
                    //    {
                    //        e.Handled = true;
                    //    }
                    //}

                    //catch (Exception ex)
                    //{
                    //    MessageBox.Show(ex.Message.ToString());
                    //}

            e.Handled = true;
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MRP");
                        FrmV.Show(this);

                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_DoubleClick_1(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MRP");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Enter_1(object sender, EventArgs e)
        {
            try
            {
                LblHp.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Leave_1(object sender, EventArgs e)
        {
            try
            {
                LblHp.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_KeyDown_1(object sender, KeyEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MRP");
                        FrmV.Show(this);

                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MRP");
                    FrmV.Show(this);
                    e.Handled = true;

                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                CodeGen();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

    

         

        private void TbCMRP_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCMRP.SelectedTab.Text == "Edit")
                {


                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");

                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        DtData1.Rows.Clear();
                        DtData2.Rows.Clear();
                        DtData3.Rows.Clear();

                        GrdAssembly.DataSource = DtData1;
                        GrdSubAssy.DataSource = DtData2;
                        GrdMaterial.DataSource = DtData3;

                        
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        TxtYear.Enabled = true;
                        Cmbmonth.Enabled = true;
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

        private void GrdType_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                DataTable Dt = new DataTable();
                
                if (Convert.ToString(GrdType.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdType.CurrentCell.ColumnIndex == 3)
                    {

                        BtnProcess.Visible = false;
                        SW.SetFunctionalrights("Purchase", "Material Requirement Plan");
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        string sp = (Convert.ToString(GrdType.CurrentRow.Cells[0].Value));
                        TxtMRPNo.Text = Convert.ToString(GrdType.CurrentRow.Cells[0].Value);
                        string[] no = sp.Split('/');
                        TxtMRPNo.Text = no[0].Substring(no[0].Length - 5, 5);
                        TxtMRPDate.Text = Convert.ToString(GrdType.CurrentRow.Cells[1].Value);
                         


                        DisplayHeaderTable(Convert.ToString(GrdType.CurrentRow.Cells[0].Value),"SelectHd");
                        


                        Dt = BL.SelectMRP(TxtLocationCode.Text + "" + TxtMRPNo.Text + "/" + TxtAccYear.Text, TxtFromDate.Text, TxtToDate.Text, TxtLocationCode.Text, "FGItem", Convert.ToDouble(TxtJCNo.Text),Cmbmonth.Text,TxtYear.Text);
                        GrdAssembly.DataSource = Dt;
                        SW.SWRowHeaderNocomp(GrdAssembly);
                        GrdAssembly.AutoSizeCols();

                        Dt = BL.SelectMRP(TxtLocationCode.Text + "" + TxtMRPNo.Text + "/" + TxtAccYear.Text, TxtFromDate.Text, TxtToDate.Text, TxtLocationCode.Text, "SFGItem", Convert.ToDouble(TxtJCNo.Text),Cmbmonth.Text,TxtYear.Text);
                        GrdSubAssy.DataSource = Dt;
                        SW.SWRowHeaderNocomp(GrdSubAssy);
                        GrdSubAssy.AutoSizeCols();

                        Dt = BL.SelectMRP(TxtLocationCode.Text + "" + TxtMRPNo.Text + "/" + TxtAccYear.Text, TxtFromDate.Text, TxtToDate.Text, TxtLocationCode.Text, "Items", Convert.ToDouble(TxtJCNo.Text),Cmbmonth.Text,TxtYear.Text);
                        GrdMaterial.DataSource = Dt;
                        SW.SWRowHeaderNocomp(GrdMaterial);
                        GrdMaterial.AutoSizeCols();

                        //Dt = BL.SelectMRP(TxtLocationCode.Text + "" + TxtMRPNo.Text + "/" + TxtAccYear.Text, TxtFromDate.Text, TxtToDate.Text, TxtLocationCode.Text, "Items", Convert.ToDouble(TxtJCNo.Text));
                        //GrdStandard.DataSource = Dt;
                        //SW.SWRowHeaderNocomp(GrdStandard);
                        //GrdStandard.AutoSizeCols();

                        GrdAssembly.AllowEditing = false;
                        GrdSubAssy.AllowEditing = false;
                        GrdMaterial.AllowEditing = false;
                        GrdStandard.AllowEditing = false;
                        TxtYear.Enabled = false;
                        Cmbmonth.Enabled = false;
                        TbCMRP.SelectedTab = Add;
                        GrdAssembly.Focus();
                        SW.SWFormButtonStatus(this, "Update");

                    }
                    else if (GrdType.CurrentCell.ColumnIndex == 4)
                    {
                        SW.SetFunctionalrights("Purchase", "Material Requirement Plan");
                        //if (MdlAuto.StrDelete == "1")
                        //{
                        //    MessageBox.Show("Delete not allow", CompanyName);
                        //    return;
                        //}
                        
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                             String StrDeleteErrorResult;
                            System.Data.DataTable DeleteDtData = new System.Data.DataTable();
                            DeleteDtData = BL.SelectMRP(Convert.ToString(GrdType.CurrentRow.Cells[0].Value), "", "", "", "Delete", 0,"","");
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                TxtSMrpNo.Clear();
                                FillGrid();
                                 
                            }
                            else
                            {
                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                            }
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



        public void DisplayHeaderTable(String MRPNo, String Type)
        {
            try
            {
                System.Data.DataTable DT = new System.Data.DataTable();
                DT = BL.SelectMRP(MRPNo, "", "", "", "SelectHd", 0,"","");
                if (DT.Rows.Count > 0)
                {
                    for (int i = 0; i < DT.Rows.Count; i++)
                    {
                        if (Convert.ToString(DT.Rows[i]["MRPDate"]) == "")
                        {
                            TxtMRPDate.Text = "";
                        }
                        else
                        {
                            TxtMRPDate.Text = Convert.ToDateTime(DT.Rows[i]["MRPDate"]).ToString("dd/MM/yyyy");
                        }
                        if (Convert.ToString(DT.Rows[i]["FromDate"]) == "")
                        {
                            TxtFromDate.Text = "";
                        }
                        else
                        {
                            TxtFromDate.Text = Convert.ToDateTime(DT.Rows[i]["FromDate"]).ToString("dd/MM/yyyy");
                        }
                        if (Convert.ToString(DT.Rows[i]["ToDate"]) == "")
                        {
                            TxtToDate.Text = "";
                        }
                        else
                        {
                            TxtToDate.Text = Convert.ToDateTime(DT.Rows[i]["ToDate"]).ToString("dd/MM/yyyy");
                        }
                        TxtLocationCode.Text = DT.Rows[i]["LocationCode"].ToString();
                        TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", DT.Rows[i]["LocationCode"].ToString());
                        TxtAccYear.Text = DT.Rows[i]["AccYear"].ToString();
                        TxtJCNo.Text = DT.Rows[i]["JCNo"].ToString();
                        txtRemarks.Text = DT.Rows[i]["Remarks"].ToString();
                        CmdSchType.Text = DT.Rows[i]["SchType"].ToString();
                        TxtYear.Text = DT.Rows[i]["SchYear"].ToString();
                        Cmbmonth.Text = DT.Rows[i]["SchMonth"].ToString();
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

        private void TxtSMrpNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("MRPSelect");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MRP");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSMrpNo_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp1.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSMrpNo_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp1.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSMrpNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("MRPSelect");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MRP");
                        FrmV.Show(this);

                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSMrpNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("MRPSelect");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MRP");
                    FrmV.Show(this);
                    e.Handled = true;

                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSMrpNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSMrpNo.Text != "")
                {
                    System.Data.DataTable Dt = new System.Data.DataTable();
                    Dt = BL.SelectMRP(TxtSMrpNo.Text, "", "", "", "SelectHd", 0,"","");
                    int row = Dt.Rows.Count;
                    GrdType.Rows.Clear();
                    if (row > 0)
                    {
                        for (int i = 0; i < row; i++)
                        {
                            GrdType.Rows.Add();
                            GrdType.Rows[i].Cells[0].Value = Dt.Rows[i]["MRPNo"].ToString();
                            GrdType.Rows[i].Cells[1].Value = Convert.ToDateTime(Dt.Rows[i]["MRPDate"]).ToString("dd/MM/yyyy");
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

        private void TxtJCNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmdSchType.Text == "Customer Schedule")
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("JC");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MRP");
                        FrmV.Show(this);

                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJCNo_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp2.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJCNo_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp2.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJCNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        if (CmdSchType.Text == "Customer Schedule")
                        {
                            Callsearch("JC");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MRP");
                            FrmV.Show(this);
                        }
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJCNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (CmdSchType.Text == "Customer Schedule")
                    {
                        Callsearch("JC");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MRP");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
                e.Handled = true;
            }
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
                    SW.SetFunctionalrights("Purchase", "Material Requirement Plan");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    
                    SW.SWCntrlsClear(this);
                    DtData1.Rows.Clear();
                    DtData2.Rows.Clear();
                    DtData3.Rows.Clear();

                    GrdAssembly.DataSource = DtData1;
                    GrdSubAssy.DataSource = DtData2;
                    GrdMaterial.DataSource = DtData3;
                    GrdTenSchedule.Rows.Clear();
                    PnlSchedule.Visible = false;
                    SW.SWCntrlsClear(this);
                    BtnProcess.Visible = true;
                    CmdSchType.Text = "Customer Schedule";
                    Cmbmonth.SelectedIndex = -1;
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    TxtYear.Enabled = true;
                    Cmbmonth.Enabled = true;
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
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
                if (TxtMRPNo.Text == "")
                {
                    MessageBox.Show("MRP No should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtLocationCode.Focus();
                }
                else
                {
                    if (SW.ValidateForm(this))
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
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMRPNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            FillGrid();
        }

        private void BtnExcelExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
             //GrdTenMaterial.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                GrdAssembly.SaveExcel(sfd.FileName, "FG", FileFlags.IncludeFixedCells);
                GrdSubAssy.SaveExcel(sfd.FileName, "SubAssy", FileFlags.IncludeFixedCells);
                GrdMaterial.SaveExcel(sfd.FileName, "Material", FileFlags.IncludeFixedCells);
                GrdStandard.SaveExcel(sfd.FileName, "Standard", FileFlags.IncludeFixedCells);
             System.Diagnostics.Process.Start(sfd.FileName);
                
            }
        }

        private void CmdSchType_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void CmdSchType_SelectedIndexChanged(object sender, EventArgs e)
        {
            //if (CmdSchType.Text == "Tentative")
            //{
            //    PnlSchedule.Visible = true;
            //}
            //else
            //{
            //    PnlSchedule.Visible = false;
            //}
        }

        private void BtnOk_Click(object sender, EventArgs e)
        {
            if (SW.SWGridValidate(GrdTenSchedule))
            {
                PnlSchedule.Visible = false;
            }
        }

        private void BtnCncel_Click(object sender, EventArgs e)
        {
            PnlSchedule.Visible = false;
        }

        private void GrdTenSchedule_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                
                int keyCode = (int)Keys.F1;

                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdTenSchedule.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MRP");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdTenSchedule, 1, 13);
                }
                else if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdTenSchedule);
                }


                SW.SWRowHeaderNo(GrdTenSchedule);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  

        }

        private void GrdTenSchedule_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (GrdTenSchedule.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MRP");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void GrdTenSchedule_CellMouseDoubleClick(object sender, DataGridViewCellMouseEventArgs e)
        {

        }

        private void GrdTenSchedule_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdTenSchedule.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MRP");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void button1_Click(object sender, EventArgs e)
        {

        }

        private void GrdStandard_Click(object sender, EventArgs e)
        {

        }

        

         

    }
}
