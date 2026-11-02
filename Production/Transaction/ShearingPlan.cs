using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.IO;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.Data.OleDb;
using CrystalDecisions.CrystalReports.Engine;
using CrystalDecisions.Shared;
using CrystalDecisions.ReportSource;
using System.Reflection;
using System.Net;
using System.Net.Mail;
using System.Globalization;
using System.Diagnostics;

using System;
using System.IO;
using System.Net;
using System.Windows.Forms;

using System.Web.Script.Serialization;

namespace SWOT_MFG
{
    public partial class ShearingPlan : Form
    {
        SWOTCommon SW = new SWOTCommon();
        SWOTCommonNew SW1 = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult, TmpInc;
        //String Itemcode;
        //double GST1 = 0;
        //int PndFlag = 1;
        int _intIncNo, _RevIncNo;
        //String TmprevInc;
        //private static string CostEstimationNo, RefWoNo = "";
        DataTable DtAllocate1 = new DataTable();
        DataTable DtData1 = new DataTable();
        //DataRow DRow1;
        DataTable DtAllocate2 = new DataTable();
        DataTable DtData2 = new DataTable();
        //DataRow DRow2;
        DataTable DtData = new DataTable();
        DataTable DtAllocate = new DataTable();
        DataRow DRow = null;

        DataTable dtSl = new DataTable();
        int ColorCount;
        string allow = "";
        String UplodeFile = "";
        string FileExtension = "";
        string DrawingPath = "";
        string Approve = "";
        int UploadRow = -1;
        SaveFileDialog sfd = new SaveFileDialog();

        public ShearingPlan()
        {
            InitializeComponent();
        }

        private void tabPage2_Click(object sender, EventArgs e)
        {

        }
        public void DisplayHeaderTable(String Type, String EntryNo)
        {
            try
            {
                DataTable dt = new DataTable();
                dt = BL.ShearingPlan(EntryNo, Type, "", "", "");
                if (dt.Rows.Count > 0)
                {
                    int i = 0;
                    while (i <= dt.Rows.Count - 1)
                    {
                       
                        textBox1.Text = dt.Rows[i]["LocationCode"].ToString();
                        textBox2.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", textBox1.Text);
                        //textBox3.Text = dt.Rows[i]["EntryNo"].ToString();
                        textBox4.Text = dt.Rows[i]["AccYear"].ToString();
                        if (Convert.ToString(dt.Rows[i]["EntryDate"]) == "")
                        {
                            textBox7.Text = "";
                        }
                        else
                        {
                            textBox7.Text = (Convert.ToDateTime(dt.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy"));
                        }
                        textBox5.Text = dt.Rows[i]["ProductionScheduleNo"].ToString();
                        textBox8.Text = dt.Rows[i]["ProductionScheduleDate"].ToString();
                        textBox6.Text = dt.Rows[i]["PartNo"].ToString();
                        textBox9.Text = dt.Rows[i]["Quantity"].ToString();
                        textBox14.Text = dt.Rows[i]["TotalQuantity"].ToString();

                        comboBox1.Text = dt.Rows[i]["ConversionType"].ToString();
                        if (Convert.ToString(dt.Rows[i]["FromDate"]) == "")
                        {
                            TxtFromDate.Text = "";
                        }
                        else
                        {
                            TxtFromDate.Text = (Convert.ToDateTime(dt.Rows[i]["FromDate"]).ToString("dd/MM/yyyy"));
                        }

                        if (Convert.ToString(dt.Rows[i]["Todate"]) == "")
                        {
                            TxtTodate.Text = "";
                        }
                        else
                        {
                            TxtTodate.Text = (Convert.ToDateTime(dt.Rows[i]["Todate"]).ToString("dd/MM/yyyy"));
                        }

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
        //public void DisplayDtTable(String Type, String EntryNo)
        //{
        //    try
        //    {
        //        DataTable dt = new DataTable();
        //        dt = BL.ShearingPlan(EntryNo, Type, "", "", "");

        //        if (dt.Rows.Count > 0)
        //        {
        //            dataGridView2.Rows.Clear();
        //            int i = 0;
        //            while (i < dt.Rows.Count)
        //            {
        //                dataGridView2.Rows[i].Cells[0].Value = dt.Rows[i]["ItemCode"].ToString();
        //                dataGridView2.Rows[i].Cells[1].Value = dt.Rows[i]["ItemName"].ToString(); //dt.Rows[i]["JobcardDate"].ToString();
        //                dataGridView2.Rows[i].Cells[2].Value = dt.Rows[i]["CustomerPartNo"].ToString();
        //                dataGridView2.Rows[i].Cells[3].Value = dt.Rows[i]["Norms"].ToString();
        //                dataGridView2.Rows[i].Cells[4].Value = dt.Rows[i]["Quantity"].ToString();
        //                dataGridView2.Rows[i].Cells[5].Value = dt.Rows[i]["NCPB"].ToString();
                      
        //                i += 1;
        //            }
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = strace.GetFrame(0);
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}
        public void DisplayDtTable(string Type, string EntryNo)
        {
            try
            {
                DataTable dt = BL.ShearingPlan(EntryNo, Type, "", "", "");

                dataGridView2.Rows.Clear();

                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        // ADD new row first
                        int rowIndex = dataGridView2.Rows.Add();

                        dataGridView2.Rows[rowIndex].Cells[0].Value = dt.Rows[i]["ItemCode"].ToString();
                        dataGridView2.Rows[rowIndex].Cells[1].Value = dt.Rows[i]["ItemName"].ToString();
                        dataGridView2.Rows[rowIndex].Cells[2].Value = dt.Rows[i]["CustomerPartNo"].ToString();
                        dataGridView2.Rows[rowIndex].Cells[3].Value = dt.Rows[i]["Norms"].ToString();
                        dataGridView2.Rows[rowIndex].Cells[4].Value = dt.Rows[i]["Quantity"].ToString();
                        dataGridView2.Rows[rowIndex].Cells[5].Value = dt.Rows[i]["NCPB"].ToString();
                        dataGridView2.Rows[rowIndex].Cells[6].Value = dt.Rows[i]["LayOutNo"].ToString();
                        dataGridView2.Rows[rowIndex].Cells[7].Value = dt.Rows[i]["ChildPartNo"].ToString();
                        dataGridView2.Rows[rowIndex].Cells[8].Value = dt.Rows[i]["ChildPartName"].ToString();
                        dataGridView2.Rows[rowIndex].Cells[9].Value = dt.Rows[i]["CustomerPartNo"].ToString();
                        dataGridView2.Rows[rowIndex].Cells[10].Value = dt.Rows[i]["Laser"].ToString();
                        // OPTIONAL (if you have column)
                        // dataGridView2.Rows[rowIndex].Cells[6].Value = dt.Rows[i]["ShearingPlanNo"].ToString();
                    }

                    SW.SWGridColor(dataGridView2);
                    SW.SWRowHeaderNo(dataGridView2);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        public void DisplayDtTableLaser(string Type, string EntryNo)
        {
            try
            {
                DataTable dt = BL.ShearingPlan(EntryNo, Type, "", "", "");

                GrdLaser.Rows.Clear();

                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        // ADD new row first
                        int rowIndex = GrdLaser.Rows.Add();

                        GrdLaser.Rows[rowIndex].Cells[0].Value = dt.Rows[i]["PrudScheNo"].ToString();
                        GrdLaser.Rows[rowIndex].Cells[1].Value = dt.Rows[i]["FGItemCode"].ToString();
                        GrdLaser.Rows[rowIndex].Cells[2].Value = dt.Rows[i]["FGItemName"].ToString();
                        GrdLaser.Rows[rowIndex].Cells[3].Value = dt.Rows[i]["CustomerPartNo"].ToString();
                        GrdLaser.Rows[rowIndex].Cells[4].Value = dt.Rows[i]["SchQty"].ToString();
                        GrdLaser.Rows[rowIndex].Cells[5].Value = dt.Rows[i]["ChildPartQty"].ToString();
                        GrdLaser.Rows[rowIndex].Cells[6].Value = dt.Rows[i]["NCPB"].ToString();
                        GrdLaser.Rows[rowIndex].Cells[7].Value = dt.Rows[i]["ChildPartBlank"].ToString();
                        GrdLaser.Rows[rowIndex].Cells[8].Value = dt.Rows[i]["ChildBlankName"].ToString();
                        GrdLaser.Rows[rowIndex].Cells[9].Value = dt.Rows[i]["CustomerPartNo1"].ToString();
                        GrdLaser.Rows[rowIndex].Cells[10].Value = dt.Rows[i]["Thickness"].ToString();



                        //DataGridViewComboBoxColumn rmColumn = GrdLaser.Columns[11] as DataGridViewComboBoxColumn;

                        //if (rmColumn != null)
                        //{
                        //    rmColumn.Items.Clear();

                        //    // Get RMCode values from Edit DataTable
                        //    foreach (DataRow dr in dt.Rows)
                        //    {
                        //        string rmCode = dr["RMCode"].ToString().Trim();

                        //        if (!string.IsNullOrEmpty(rmCode) &&
                        //            !rmColumn.Items.Contains(rmCode))
                        //        {
                        //            rmColumn.Items.Add(rmCode);
                        //        }
                        //    }
                        //}


                        //string rmCode1 = dt.Rows[i]["RMCode"].ToString().Trim();

                        //if (!string.IsNullOrEmpty(rmCode1))
                        //{
                        //    GrdLaser.Rows[rowIndex].Cells[11].Value = rmCode1;
                        //}
                        //else
                        //{
                        //    GrdLaser.Rows[rowIndex].Cells[11].Value = null;
                        //}

                        List<string> rmCodes = new List<string>();

                        foreach (DataRow dr in dt.Rows)
                        {
                            string code = dr["RMCode"].ToString().Trim();

                            if (!string.IsNullOrEmpty(code) && !rmCodes.Contains(code))
                            {
                                rmCodes.Add(code);
                            }
                        }


                        string thickness = dt.Rows[i]["Thickness"].ToString().Trim();
                        string rmCode = dt.Rows[i]["RMCode"].ToString().Trim();

                        DataGridViewComboBoxCell cell =
                            (DataGridViewComboBoxCell)GrdLaser.Rows[rowIndex].Cells[11];

                        cell.Items.Clear();

                        if (Convert.ToDecimal(thickness) > 0)
                        {
                            foreach (string code in rmCodes)
                            {
                                cell.Items.Add(code);
                            }

                            if (!string.IsNullOrEmpty(rmCode))
                            {
                                cell.Value = rmCode;
                            }
                        }
                        else
                        {
                            cell.Value = null;
                        }


                        GrdLaser.Rows[rowIndex].Cells[11].Value = dt.Rows[i]["RMCode"].ToString();
                        GrdLaser.Rows[rowIndex].Cells[12].Value = dt.Rows[i]["RMName"].ToString();
                        GrdLaser.Rows[rowIndex].Cells[13].Value = dt.Rows[i]["RmCustPartNo"].ToString();
                        GrdLaser.Rows[rowIndex].Cells[14].Value = dt.Rows[i]["RequdRmQty"].ToString();
                        GrdLaser.Rows[rowIndex].Cells[15].Value = dt.Rows[i]["Laser"].ToString();
                        GrdLaser.Rows[rowIndex].Cells[17].Value = dt.Rows[i]["ImagePath"].ToString();

                        if (Convert.ToString(dt.Rows[i]["PrudScheDate"]) == "")
                        {
                            GrdLaser.Rows[rowIndex].Cells[18].Value = "";
                        }
                        else
                        {
                            GrdLaser.Rows[rowIndex].Cells[18].Value = (Convert.ToDateTime(dt.Rows[i]["PrudScheDate"]).ToString("dd/MM/yyyy"));
                        }

                      
                    }

                    SW.SWGridColor(GrdLaser);
                    SW.SWRowHeaderNo(GrdLaser);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        private void dataGridView1_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {

                Blayer BLDel = new Blayer();
                if (Convert.ToString(dataGridView1.CurrentRow.Cells["EntryNo"].Value) != "")
                {
                    if (dataGridView1.CurrentCell.ColumnIndex == 0)
                    {

                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        SW.SetFunctionalrights("Production", "ShearingPlan");
                        SW.SWFormButtonStatus(this, StrAction);
                        //textBox4.Text = dataGridView1.CurrentRow.Cells["LocationCode"].Value.ToString();
                        //textBox3.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", textBox4.Text);
                        string sp = (Convert.ToString(dataGridView1.CurrentRow.Cells["EntryNo"].Value));
                        string[] sps;
                        sps = sp.Split("/".ToCharArray());
                        textBox3.Text = sps[0].Substring(Convert.ToInt32(textBox1.Text.Length));
                        textBox4.Text = sps[1];
                        DisplayHeaderTable("SelectHd", Convert.ToString(dataGridView1.CurrentRow.Cells["EntryNo"].Value));
                        DisplayDtTable("SelectDt", Convert.ToString(dataGridView1.CurrentRow.Cells["EntryNo"].Value));
                        DisplayDtTableLaser("SelectDtLaser", Convert.ToString(dataGridView1.CurrentRow.Cells["EntryNo"].Value));
                        tabControl1.SelectedTab = tabPage1;
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (dataGridView1.CurrentCell.ColumnIndex == 1)
                    {

                        SW.SetFunctionalrights("Production", "ShearingPlan");
                        SW.SWFormButtonStatus(this, "Delete");


                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }


                        DataTable DtInc = new DataTable();
                        DataTable DtMaxInc = new DataTable();


                        StrAction = "Delete";



                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            //textBox4.Text = dataGridView1.CurrentRow.Cells["LocationCode"].Value.ToString();
                            //textBox5.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", textBox4.Text);
                            string sp = (Convert.ToString(dataGridView1.CurrentRow.Cells["EntryNo"].Value));
                            string[] sps;
                            sps = sp.Split("/".ToCharArray());
                            textBox3.Text = sps[0].Substring(Convert.ToInt32(textBox4.Text.Length));
                            textBox4.Text = sps[1];
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.ShearingPlan(sp, "Delete", "", "", "");
                            //DeleteDtData = BL.ProductionEntry(sp, "Delete", "", "", "");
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


                            DtData.Rows.Clear();
                            dataGridView2.Rows.Clear();
                            SW.SWCntrlsClear(this);
                            SW.SWGetUserLocation(MdlAuto.StrUserName, textBox4, textBox3);
                            CodeGen();
                            FillGrid();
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

        private void textBox1_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingPlan");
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
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingPlan");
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

                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingPlan");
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
                    case "Location":
                        SW.SWComSearch("select distinct Locationcode,locationname from tbl_location where 1=1",
                        "Location", "Locationcode", "Locationname", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "ProductionScheduleNo":
                        //SW.SWComSearch("select distinct a.GrdJobOrderNo,b.JobOrderDt,a.itemcode,a.Quantity from Tbl_JobOrderdt a inner join Tbl_JobOrderHd b on a.joborderno=b.joborderno",// where d.OpCode='"+textBox1.Text+"'",
                        SW.SWComSearch("select ProductionScheduleNo,ProductionScheduleDate,PartNo,Quantity from ViewShearingPlan where 1=1",
                            "ProductionScheduleNo", "ProductionScheduleNo", "ProductionScheduleDate", this, "where", "Production ScheduleNo", "Production ScheduleDate", "Desc", "PartNo", "Part No", "Quantity", "Quantity", "", "", "", "", "", "", "", 0, "");
                        break;
                    //case "EntryNo":
                    //    SW.SWComSearch("select distinct a.entryno,a.entrydate from Tbl_ShearingPlanHd a inner join Tbl_ShearingPlanDt b on a.entryno=b.entryno",
                    //    "EntryNo", "a.entryno", "a.entrydate", this, "", "Entry No", "Entry Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //    break;
                    case "ProschNo":

                       //// SW.SWComSearch("select distinct ProductionScheduleNo,ProductionScheduleDate,PartNo from Tbl_ShearingPlanHd where 1=1", "ProschNo", "ProductionScheduleNo", "ProductionScheduleDate", this, "where", "Production ScheduleNo", "Production ScheduleDate", "Desc", "PartNo", "FG PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                       // SW.SWComSearch("select distinct ProductionScheduleNo,ProductionScheduleDate,PartNo,CustomerPartNo from Tbl_ShearingPlanHd a inner join tbl_itemhd b on a.PartNo=b.itemcode where 1=1", "ProschNo", "ProductionScheduleNo", "ProductionScheduleDate", this, "where", "Production ScheduleNo", "Production ScheduleDate", "Desc", "PartNo", "FG PartNo", "CustomerPartNo", "CustomerPartNo", "", "", "", "", "", "", "", 0, "");
                       
                        if(comboBox2.Text=="Shearing")
                        {
                            SW.SWComSearch("select distinct ProductionScheduleNo,ProductionScheduleDate,PartNo,CustomerPartNo from Tbl_ShearingPlanHd a inner join tbl_itemhd b on a.PartNo=b.itemcode where ConversionType='" + comboBox2.Text + "'", "ProschNo", "ProductionScheduleNo", "ProductionScheduleDate", this, "where", "Production ScheduleNo", "Production ScheduleDate", "Desc", "PartNo", "FG PartNo", "CustomerPartNo", "CustomerPartNo", "", "", "", "", "", "", "", 0, "");
                       
                        }
                        else if (comboBox2.Text == "Laser")
                        {
                            SW.SWComSearch("select distinct PrudScheNo,PrudScheDate,FGItemCode ,c.CustomerPartNo from Tbl_ShearingPlanHd a inner join Tbl_ShearingPlanlaser c on a.EntryNo=c.EntryNo inner join  tbl_itemhd b on c.FGItemCode=b.itemcode where  ConversionType ='" + comboBox2.Text + "'", "ProschNo", "PrudScheNo", "PrudScheDate", this, "where", "Production ScheduleNo", "Production ScheduleDate", "Desc", "FGItemCode", "FG PartNo", "c.CustomerPartNo", "CustomerPartNo", "", "", "", "", "", "", "", 0, "");
                       
                        }
                        else
                        {
                            SW.SWComSearch("select distinct ProductionScheduleNo,ProductionScheduleDate,PartNo,CustomerPartNo from Tbl_ShearingPlanHd a inner join tbl_itemhd b on a.PartNo=b.itemcode where 1=1", "ProschNo", "ProductionScheduleNo", "ProductionScheduleDate", this, "where", "Production ScheduleNo", "Production ScheduleDate", "Desc", "PartNo", "FG PartNo", "CustomerPartNo", "CustomerPartNo", "", "", "", "", "", "", "", 0, "");
                       
                        }
                        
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
                        textBox1.Text = FrmView.listvar;
                        textBox2.Text = FrmView.ListSubVar;
                        CodeGen();
                        break;
                    case "ProductionScheduleNo":
                        textBox5.Text = FrmView.listvar;
                        textBox8.Text = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                        textBox6.Text = FrmView.ListSubVar1;
                        textBox9.Text = FrmView.ListSubVar2;
                        Shearingplan();
                        break;
                    case "EntryNo":
                        textBox13.Text = FrmView.listvar;
                        textBox12.Text = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                        break;
                    case "ProschNo":
                        textBox15.Text = FrmView.listvar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        //private void Shearingplan()
        //{
        //    DataTable Dt = new DataTable();
        //    Dt = BL.ProductionEntry(textBox6.Text, "ChildPart", "", "", "");
        //    if (Dt.Rows.Count > 0)
        //    {
        //        dataGridView2.Rows.Clear();
        //        for (int i = 0; i < Dt.Rows.Count; i++)
        //        {
        //            dataGridView2.Rows.Add();
        //            dataGridView2.Rows[i].Cells[0].Value = Dt.Rows[i]["Final_ItemCode"].ToString();
        //            dataGridView2.Rows[i].Cells[1].Value = Dt.Rows[i]["Final_ItemName"].ToString();
        //            dataGridView2.Rows[i].Cells[2].Value = SW.SWGet_Name("CustomerPartNo", "tbl_itemhd", "itemcode", Dt.Rows[i]["Final_ItemCode"].ToString());
        //            dataGridView2.Rows[i].Cells[3].Value = Dt.Rows[i]["Final_Norms"].ToString();
        //            Double Qty;
        //            Qty = (Convert.ToDouble(textBox9.Text) * dataGridView2.Rows[i].Cells[3].Value);
        //            dataGridView2.Rows[i].Cells[4].Value = Qty;

        //        }
        //    }
        //}
        private void Shearingplan()
        {
            DataTable Dt = BL.ShearingPlan(textBox6.Text, "ChildPart", "", "", "");

            if (Dt != null && Dt.Rows.Count > 0)
            {
                dataGridView2.Rows.Clear();
                double multiplier = Convert.ToDouble(string.IsNullOrEmpty(textBox9.Text) ? "0" : textBox9.Text);

                for (int i = 0; i < Dt.Rows.Count; i++)
                {
                    int rowIndex = dataGridView2.Rows.Add();
                    var row = Dt.Rows[i];

                    dataGridView2.Rows[rowIndex].Cells[0].Value = row["Final_ItemCode"].ToString();
                    dataGridView2.Rows[rowIndex].Cells[1].Value = row["Final_ItemName"].ToString();

                    // Now pulling directly from the DataTable - no extra DB call needed
                    dataGridView2.Rows[rowIndex].Cells[2].Value = SW.SWGet_Name("CustomerPartNo", "tbl_itemhd", "itemcode", row["Final_ItemCode"].ToString()); //row["Final_CustomerPartNo"].ToString();

                    double norms = Convert.ToDouble(row["Final_Norms"]);
                    dataGridView2.Rows[rowIndex].Cells[3].Value = norms;
                    dataGridView2.Rows[rowIndex].Cells[5].Value = Convert.ToDouble(row["NCPB"]);
                    dataGridView2.Rows[rowIndex].Cells[6].Value = row["LayOutNo"];
                    dataGridView2.Rows[rowIndex].Cells[7].Value = row["materialcode"];
                    dataGridView2.Rows[rowIndex].Cells[8].Value = SW.SWGet_Name("ItemName", "tbl_itemhd", "itemcode", row["materialcode"].ToString()); //row["materialcode"];
                    dataGridView2.Rows[rowIndex].Cells[9].Value = SW.SWGet_Name("CustomerPartNo", "tbl_itemhd", "itemcode", row["materialcode"].ToString());
                    //String Laser = SW.SWGet_Name("ChkLaser", "tbl_itemhd", "itemcode", row["Final_ItemCode"].ToString()); 
                    
                    //if(Laser=="1")
                    //{
                    //    dataGridView2.Rows[rowIndex].Cells[10].Value ="Laser";
                    //}
                    //else
                    //{
                    //    dataGridView2.Rows[rowIndex].Cells[10].Value = "Shearing";
                    //}

                    String Laser = Convert.ToString(row["ChkLaser"]);
                    if (Laser == "0")
                    {
                        dataGridView2.Rows[rowIndex].Cells[10].Value = "Shearing";
                    }
                   
                }

                SW.SWGridColor(dataGridView2);
                SW.SWRowHeaderNo(dataGridView2);
                // After loading, run the calculation once in case textBox9 already has a value
                UpdateGridCalculations();
            }
        }
    

        private void CodeGen()
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    //if (comboBox1.Text == "Laser")


                      _intIncNo = SW.SWGetMaxCodeThree("Tbl_ShearingPlanHd", "IncNo", "LocationCode", textBox1.Text, "AccYear", SWOT_MFG.MdlAuto.StrAccYear, "ConversionType", comboBox1.Text);
         
                       // _intIncNo = SW.SWGetMaxCode("Tbl_ShearingPlanHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, textBox1.Text);
                       // textBox3.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));

                    String  TmpInc = Convert.ToString(string.Format("{0:D5}", _intIncNo));

                        textBox7.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                        textBox4.Text = Convert.ToString(SW.STGenAccYear().ToString());

                        if (SW.SWValidateDate(Convert.ToDateTime(textBox7.Text).ToString("MM/dd/yyyy")) == false)
                        {
                            textBox7.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                        }

                        if (comboBox1.Text == "Laser")
                        {
                            textBox3.Text = "L" + TmpInc;
                        }
                        else
                        {
                            textBox3.Text =  TmpInc ;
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
        private void textBox5_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ProductionScheduleNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingPlan");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void textBox5_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {

                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("ProductionScheduleNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingPlan");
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

        private void textBox5_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {

                    Callsearch("ProductionScheduleNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingPlan");
                    FrmV.Show(this);
                    e.Handled = true;

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void textBox13_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("EntryNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingPlan");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void textBox13_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {

                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("EntryNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingPlan");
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

        private void textBox13_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {

                    Callsearch("EntryNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingPlan");
                    FrmV.Show(this);
                    e.Handled = true;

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
                    if (SW.SWGridValidate(dataGridView2))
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
                MessageBox.Show(ex.Message.ToString());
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
        private void CreateDtDataSchema()
        {
            if (DtData.Columns.Count > 0) return;

            DtData.Columns.Add("EntryNo", typeof(string));
            DtData.Columns.Add("ItemCode", typeof(string));
            DtData.Columns.Add("ItemName", typeof(string));
            DtData.Columns.Add("CustomerPartNo", typeof(string));
            DtData.Columns.Add("Norms", typeof(decimal));
            DtData.Columns.Add("Quantity", typeof(decimal));
            DtData.Columns.Add("NCPB", typeof(decimal));
            DtData.Columns.Add("ShearingPlanNo", typeof(string));
            DtData.Columns.Add("LayOutNo", typeof(string));
            DtData.Columns.Add("ChildPartNo", typeof(string));
            DtData.Columns.Add("ChildPartName", typeof(string));
            DtData.Columns.Add("CustomerPartNo1", typeof(string));
            DtData.Columns.Add("Laser", typeof(string));
            DtData.Columns.Add("SINO", typeof(int));


            DtData1.Columns.Add("EntryNo", typeof(string));
            DtData1.Columns.Add("PrudScheNo", typeof(string));
            DtData1.Columns.Add("FGItemCode", typeof(string));
            DtData1.Columns.Add("FGItemName", typeof(string));
            DtData1.Columns.Add("CustomerPartNo", typeof(string));
            DtData1.Columns.Add("SchQty", typeof(decimal));
            DtData1.Columns.Add("ChildPartQty", typeof(decimal));
            DtData1.Columns.Add("NCPB", typeof(decimal));
            DtData1.Columns.Add("ChildPartBlank", typeof(string));
            DtData1.Columns.Add("ChildBlankName", typeof(string));
            DtData1.Columns.Add("CustomerPartNo1", typeof(string));
            DtData1.Columns.Add("Thickness", typeof(decimal));
            DtData1.Columns.Add("RMCode", typeof(string));
            DtData1.Columns.Add("RMName", typeof(string));
            DtData1.Columns.Add("RmCustPartNo", typeof(string));
            DtData1.Columns.Add("RequdRmQty", typeof(decimal));
            DtData1.Columns.Add("Laser", typeof(string));
            DtData1.Columns.Add("SINO", typeof(int));
            DtData1.Columns.Add("ImagePath", typeof(string));
            DtData1.Columns.Add("PrudScheDate", typeof(string));
        }

        private void InsertTable(string FlagType)
        {
            
            CreateDtDataSchema();   

            if (StrAction == "Save")
            {
                CodeGen();
            }
            DataTable DtInsert = new DataTable();

            // Clear old rows only (NOT columns)
            DtData.Rows.Clear();
            string com = textBox1.Text + textBox3.Text + "/" + textBox4.Text;
            //DtData.Columns.Add(new DataColumn("EntryNo", typeof(String)));
            //DtData.Columns.Add(new DataColumn("ItemCode", typeof(String)));
            //DtData.Columns.Add(new DataColumn("ItemName", typeof(String)));
            //DtData.Columns.Add(new DataColumn("CustomerPartNo", typeof(String)));
            //DtData.Columns.Add(new DataColumn("Norms", typeof(String)));
            //DtData.Columns.Add(new DataColumn("Quantity", typeof(String)));
            //DtData.Columns.Add(new DataColumn("NCPB", typeof(String)));
            //DtData.Columns.Add(new DataColumn("ShearingPlanNo", typeof(String)));
            //DtData.Columns.Add(new DataColumn("LayOutNo", typeof(String)));
            //DtData.Columns.Add(new DataColumn("ChildPartNo", typeof(String)));
            //DtData.Columns.Add(new DataColumn("SINO", typeof(int)));


            ////for (int i = 0; i < dataGridView2.RowCount - 1; i++)
            ////{
            ////    DRow = DtData.NewRow();
            ////    DRow["EntryNo"] = Convert.ToString(com);
            ////    DRow["ItemCode"] = Convert.ToString(dataGridView2.Rows[i].Cells[0].Value);
            ////    DRow["ItemName"] = Convert.ToString(dataGridView2.Rows[i].Cells[1].Value);
            ////    DRow["CustomerPartNo"] = Convert.ToString(dataGridView2.Rows[i].Cells[2].Value);
            ////    DRow["Norms"] = Convert.ToString(dataGridView2.Rows[i].Cells[3].Value);
            ////    DRow["Quantity"] = Convert.ToString(dataGridView2.Rows[i].Cells[4].Value);
            ////    DRow["NCPB"] = Convert.ToString(dataGridView2.Rows[i].Cells[5].Value);
            ////    DRow["ShearingPlanNo"] = Convert.ToString(dataGridView2.Rows[i].Cells[5].Value);
            ////    DRow["SINo"] = Convert.ToInt32(i + 1);
            ////    DtData.Rows.Add(DRow);
            ////    DtAllocate = DtData;
            ////}
            ////DtAllocate = DtData;


            string prefix = textBox1.Text;      // CH001
            string baseNo = textBox3.Text;      // 00001
            string yearPart = textBox4.Text;    // 2025-2026

            string baseEntryNo = prefix + baseNo;   // CH00100001

            //string entryNo = "";
            //if (comboBox1.Text != "Laser")
            //{
            //     entryNo = baseEntryNo + "/" + yearPart;
            //}
            //else
            //{
            //     entryNo = prefix+ "L" + baseNo +"/" + yearPart;
            //}
            string entryNo = baseEntryNo + "/" + yearPart;

            for (int i = 0; i < dataGridView2.RowCount - 1; i++)
            {
                DataRow DRow = DtData.NewRow();

                // EntryNo remains same
                DRow["EntryNo"] = entryNo;

                DRow["ItemCode"] = Convert.ToString(dataGridView2.Rows[i].Cells[0].Value);
                DRow["ItemName"] = Convert.ToString(dataGridView2.Rows[i].Cells[1].Value);
                DRow["CustomerPartNo"] = Convert.ToString(dataGridView2.Rows[i].Cells[2].Value);
                DRow["Norms"] = Convert.ToDecimal(dataGridView2.Rows[i].Cells[3].Value);
                DRow["Quantity"] = Convert.ToDecimal(dataGridView2.Rows[i].Cells[4].Value);
                DRow["NCPB"] = Convert.ToDecimal(dataGridView2.Rows[i].Cells[5].Value);
                DRow["LayOutNo"] = Convert.ToDecimal(dataGridView2.Rows[i].Cells[6].Value);
                DRow["ChildPartNo"] = Convert.ToString(dataGridView2.Rows[i].Cells[7].Value);
                DRow["ChildPartName"] = Convert.ToString(dataGridView2.Rows[i].Cells[8].Value);
                DRow["CustomerPartNo1"] = Convert.ToString(dataGridView2.Rows[i].Cells[9].Value);
                DRow["Laser"] = Convert.ToString(dataGridView2.Rows[i].Cells[10].Value);
                // ---- ShearingPlanNo with suffix ----
                DRow["ShearingPlanNo"] = baseEntryNo + "-" + (i + 1) + "/" + yearPart;

                DRow["SINO"] = i + 1;

                DtData.Rows.Add(DRow);
            }

            for (int i = 0; i < GrdLaser.RowCount - 1; i++)
            {
                DataRow DRow = DtData1.NewRow();

                // EntryNo remains same
                DRow["EntryNo"] = entryNo;
                DRow["PrudScheNo"] = Convert.ToString(GrdLaser.Rows[i].Cells[0].Value);
                DRow["FGItemCode"] = Convert.ToString(GrdLaser.Rows[i].Cells[1].Value);
                DRow["FGItemName"] = Convert.ToString(GrdLaser.Rows[i].Cells[2].Value);
                DRow["CustomerPartNo"] = Convert.ToString(GrdLaser.Rows[i].Cells[3].Value);
                DRow["SchQty"] = Convert.ToDecimal(GrdLaser.Rows[i].Cells[4].Value);
                DRow["ChildPartQty"] = Convert.ToDecimal(GrdLaser.Rows[i].Cells[5].Value);
                DRow["NCPB"] = Convert.ToDecimal(GrdLaser.Rows[i].Cells[6].Value);
                DRow["ChildPartBlank"] = Convert.ToString(GrdLaser.Rows[i].Cells[7].Value);
                DRow["ChildBlankName"] = Convert.ToString(GrdLaser.Rows[i].Cells[8].Value);
                DRow["CustomerPartNo1"] = Convert.ToString(GrdLaser.Rows[i].Cells[9].Value);
                DRow["Thickness"] = Convert.ToDecimal(GrdLaser.Rows[i].Cells[10].Value);
                DRow["RMCode"] = Convert.ToString(GrdLaser.Rows[i].Cells[11].Value);
                DRow["RMName"] = Convert.ToString(GrdLaser.Rows[i].Cells[12].Value);
                DRow["RmCustPartNo"] = Convert.ToString(GrdLaser.Rows[i].Cells[13].Value);
                DRow["RequdRmQty"] = Convert.ToDecimal(GrdLaser.Rows[i].Cells[14].Value);
                DRow["Laser"] = Convert.ToString(GrdLaser.Rows[i].Cells[15].Value);
                DRow["ImagePath"] = Convert.ToString(GrdLaser.Rows[i].Cells[17].Value);
                DRow["PrudScheDate"] = Convert.ToString(GrdLaser.Rows[i].Cells[18].Value);
                DRow["SINO"] = i + 1;

                DtData1.Rows.Add(DRow);
            }


            DtAllocate = DtData;
            DtAllocate1 = DtData1;




            DtInsert = BL.ShearingPlan1(textBox1.Text, com.ToString(), textBox4.Text, textBox7.Text, _intIncNo.ToString(), textBox5.Text,
            textBox8.Text, SWOT_MFG.MdlAuto.StrUserName, FlagType, DtAllocate, textBox6.Text, textBox9.Text, textBox14.Text, DtAllocate1,
            comboBox1.Text, TxtFromDate.Text, TxtTodate.Text);
      
            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("Shearing PlanNo" + " " + _intIncNo + " " + "" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SendNestingData(); 

                SW.SetFunctionalrights("Production", "ShearingPlan");
                SW.SWFormButtonStatus(this, StrAction);
                StrAction = "Save";
                BtnSubmit.Text = "&Submit";
                DtData.Rows.Clear();
                dataGridView2.Rows.Clear();
                GrdLaser.Rows.Clear();
                SW.SWCntrlsClear(this);

                if (textBox4.Text == "")
                {
                    SW.SWGetUserLocation(MdlAuto.StrUserName, textBox4, textBox3);
                }

                // FillGrid();
                CodeGen();
                textBox4.Focus();
                comboBox1.Text = "Shearing";
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }

            
        }

        private void SendNestingData()
        {
            try
            {
                List<NestingPart> parts = new List<NestingPart>();

                for (int i = 0; i < DtData1.Rows.Count; i++)
                {
                    DataRow row = DtData1.Rows[i];

                    NestingPart part = new NestingPart();

                    part.entryNo = Convert.ToString(row["EntryNo"]);
                    part.entryDate = DateTime.Now.ToString("yyyy-MM-dd'T'00:00:00.000'Z'");

                    part.prudScheNo = Convert.ToString(row["PrudScheNo"]);
                    part.fgItemCode = Convert.ToString(row["FGItemCode"]);
                    part.fgItemName = Convert.ToString(row["FGItemName"]);
                    part.customerPartNo = Convert.ToString(row["CustomerPartNo"]);

                    part.schQty = row["SchQty"] == DBNull.Value ? 0 : Convert.ToDecimal(row["SchQty"]);
                    part.childPartQty = row["ChildPartQty"] == DBNull.Value ? 0 : Convert.ToDecimal(row["ChildPartQty"]);
                    part.ncpb = row["NCPB"] == DBNull.Value ? 0 : Convert.ToDecimal(row["NCPB"]);
                    part.thickness = row["Thickness"] == DBNull.Value ? 0 : Convert.ToDecimal(row["Thickness"]);
                    part.requdRmQty = row["RequdRmQty"] == DBNull.Value ? 0 : Convert.ToDecimal(row["RequdRmQty"]);

                    part.childPartBlank = Convert.ToString(row["ChildPartBlank"]);
                    part.childBlankName = Convert.ToString(row["ChildBlankName"]);
                    part.customerPartNo1 = Convert.ToString(row["CustomerPartNo1"]);

                    part.rmCode = Convert.ToString(row["RMCode"]);
                    part.rmName = Convert.ToString(row["RMName"]);
                    part.rmCustPartNo = Convert.ToString(row["RmCustPartNo"]);

                    part.laser = Convert.ToString(row["Laser"]);
                    part.imagePath = Convert.ToString(row["ImagePath"]);

                    part.prudScheDate = DateTime.Now.ToString("yyyy-MM-dd'T'00:00:00.000'Z'");
                    part.sino = row["SINO"] == DBNull.Value ? 0 : Convert.ToInt32(row["SINO"]);
                    part.id = 0;
                   //// part.material_type = "HR";
                   // part.material_type = SW.SWGet_Name("SubGroup", "Tbl_itemhd", "ItemCode", Convert.ToString(row["RMCode"]));
                    part.material_type = Convert.ToString(row["RMCode"]);
                    parts.Add(part);
                }

                // --- Build JSON manually using StringBuilder (Zero errors guaranteed) ---
                StringBuilder sb = new StringBuilder();
                //sb.Append("[");
                sb.Append("{");
                sb.Append("\"parts\":[");

                for (int i = 0; i < parts.Count; i++)
                {
                    NestingPart p = parts[i];
                    if (i > 0) sb.Append(",");

                    sb.Append("{");
                    sb.AppendFormat("\"entryNo\":\"{0}\",", EscapeJson(p.entryNo));
                    sb.AppendFormat("\"entryDate\":\"{0}\",", EscapeJson(p.entryDate));
                    sb.AppendFormat("\"prudScheNo\":\"{0}\",", EscapeJson(p.prudScheNo));
                    sb.AppendFormat("\"fgItemCode\":\"{0}\",", EscapeJson(p.fgItemCode));
                    sb.AppendFormat("\"fgItemName\":\"{0}\",", EscapeJson(p.fgItemName));
                    sb.AppendFormat("\"customerPartNo\":\"{0}\",", EscapeJson(p.customerPartNo));
                    sb.AppendFormat("\"schQty\":{0},", p.schQty);
                    sb.AppendFormat("\"childPartQty\":{0},", p.childPartQty);
                    sb.AppendFormat("\"ncpb\":{0},", p.ncpb);
                    sb.AppendFormat("\"thickness\":{0},", p.thickness);
                    sb.AppendFormat("\"requdRmQty\":{0},", p.requdRmQty);
                    sb.AppendFormat("\"childPartBlank\":\"{0}\",", EscapeJson(p.childPartBlank));
                    sb.AppendFormat("\"childBlankName\":\"{0}\",", EscapeJson(p.childBlankName));
                    sb.AppendFormat("\"customerPartNo1\":\"{0}\",", EscapeJson(p.customerPartNo1));
                    sb.AppendFormat("\"rmCode\":\"{0}\",", EscapeJson(p.rmCode));
                    sb.AppendFormat("\"rmName\":\"{0}\",", EscapeJson(p.rmName));
                    sb.AppendFormat("\"rmCustPartNo\":\"{0}\",", EscapeJson(p.rmCustPartNo));
                    sb.AppendFormat("\"laser\":\"{0}\",", EscapeJson(p.laser));
                    sb.AppendFormat("\"imagePath\":\"{0}\",", EscapeJson(p.imagePath));
                    sb.AppendFormat("\"prudScheDate\":\"{0}\",", EscapeJson(p.prudScheDate));
                    sb.AppendFormat("\"sino\":{0},", p.sino);
                    sb.AppendFormat("\"id\":{0},", p.id);
                    sb.AppendFormat("\"material_type\":\"{0}\"", EscapeJson(p.material_type));
                    sb.Append("}");
                }

                sb.Append("]}");
                //sb.Append("]");
                string json = sb.ToString();

                string apiUrl = "http://192.168.0.13:8000/api/generate-nesting";
                //string apiUrl = "http://202.88.209.140:1319/api/Nesting/optimize";

                // --- Send using .NET 4.0 HttpWebRequest ---
                HttpWebRequest webRequest = (HttpWebRequest)WebRequest.Create(apiUrl);
                webRequest.Method = "POST";
                webRequest.ContentType = "application/json; charset=utf-8";
                webRequest.Timeout = 300000; // 5 minutes timeout

                byte[] data = Encoding.UTF8.GetBytes(json);
                webRequest.ContentLength = data.Length;

                using (Stream stream = webRequest.GetRequestStream())
                {
                    stream.Write(data, 0, data.Length);
                }

                string responseJson = string.Empty;
                try
                {
                    using (HttpWebResponse response = (HttpWebResponse)webRequest.GetResponse())
                    {
                        using (StreamReader reader = new StreamReader(response.GetResponseStream(), Encoding.UTF8))
                        {
                            responseJson = reader.ReadToEnd();
                        }

                        MessageBox.Show(
                            "Nesting API Success\n\n" + responseJson,
                            SW.strCompanyName,
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Information
                        );
                    }
                }
                catch (WebException webEx)
                {
                    if (webEx.Response != null)
                    {
                        using (StreamReader errReader = new StreamReader(webEx.Response.GetResponseStream(), Encoding.UTF8))
                        {
                            responseJson = errReader.ReadToEnd();
                        }
                    }
                    else
                    {
                        responseJson = webEx.Message;
                    }

                    MessageBox.Show(
                        "Nesting API Failed\n\n" + responseJson,
                        SW.strCompanyName,
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error
                    );
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    "API Error : " + ex.Message,
                    SW.strCompanyName,
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error
                );
            }
        }

        // Helper method to make sure special characters don't break the JSON structure
        private string EscapeJson(string str)
        {
            if (string.IsNullOrEmpty(str)) return string.Empty;
            return str.Replace("\\", "\\\\").Replace("\"", "\\\"").Replace("\r", "").Replace("\n", "");
        }

        public class NestingRequest
        {
            public List<NestingPart> parts { get; set; }
        }

        public class NestingPart
        {
            public string entryNo { get; set; }
            public string entryDate { get; set; }
            public string prudScheNo { get; set; }
            public string fgItemCode { get; set; }
            public string fgItemName { get; set; }
            public string customerPartNo { get; set; }

            public decimal schQty { get; set; }
            public decimal childPartQty { get; set; }
            public decimal ncpb { get; set; }
            public decimal thickness { get; set; }
            public decimal requdRmQty { get; set; }

            public string childPartBlank { get; set; }
            public string childBlankName { get; set; }
            public string customerPartNo1 { get; set; }

            public string rmCode { get; set; }
            public string rmName { get; set; }
            public string rmCustPartNo { get; set; }

            public string laser { get; set; }
            public string imagePath { get; set; }
            public string prudScheDate { get; set; }

            public int sino { get; set; }
            public int id { get; set; }

            public string material_type { get; set; }
        }

        private void ShearingPlan_Load(object sender, EventArgs e)
        {
            SW.SWFormColor(this);
            SW.SWLabelColor(this);

            SW.SWGridColor(dataGridView2);
            SW.SWRowHeaderNo(dataGridView2);

            SW.SWGridColor(dataGridView1);
            SW.SWRowHeaderNo(dataGridView1);

            SW.SWGridColor(GrdLaser);
            SW.SWRowHeaderNo(GrdLaser); 

            SW.SetFunctionalrights("Production", "ShearingPlan");

            GBLaser.Visible = false;
            comboBox1.Text = "Shearing";
            
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Production", "ShearingPlan");
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    DtData.Rows.Clear();
                    dataGridView2.Rows.Clear();

                    DtData1.Rows.Clear();
                    GrdLaser.Rows.Clear();

                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    textBox4.Focus();
                    FillGrid();
                    SW.SWGetUserLocation(MdlAuto.StrUserName, textBox1, textBox2);
                    CodeGen();

                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }
        private void FillGrid()
        {
            try
            {
                DataTable DTFillGrid = new DataTable();
                DTFillGrid = BL.ShearingPlan(textBox6.Text, "FillGrid", "", "", "");

                if (DTFillGrid.Rows.Count > 0)
                {
                    dataGridView1.DataSource = DTFillGrid;
                    SW.SWRowHeaderNo(dataGridView1);
                }
                else
                {
                    dataGridView1.DataSource = DTFillGrid;
                    dataGridView1.Refresh();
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
                DTFillGrid = BL.ShearingPlan("", "FillGrid1", textBox11.Text, textBox10.Text, MdlAuto.StrAccYear);


                if (DTFillGrid.Rows.Count > 0)
                {
                    dataGridView1.DataSource = DTFillGrid;
                    SW.SWRowHeaderNo(dataGridView1);
                }
                else
                {
                    dataGridView1.DataSource = DTFillGrid;
                    dataGridView1.Refresh();
                }


            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {

            try
            {
                if (tabControl1.SelectedTab.Text == "Edit")
                {
                    textBox11.Text = "01/04/" + SW.AccountYear().Substring(0, 4);
                    textBox10.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    DtData.Rows.Clear();
                    DtData1.Rows.Clear();
                    DtData2.Rows.Clear();


                    dataGridView2.Rows.Clear();
                    SW.SWCntrlsClear(this);

                    GrdLaser.Rows.Clear();
                    SW.SWCntrlsClear(this);

                    SW.SetFunctionalrights("Production", "ShearingPlan");
                    StrAction = "Save";

                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    SW.SWGetUserLocation(MdlAuto.StrUserName, textBox4, textBox3);
                    CodeGen();

             

                }
                if (StrAction == "Cancel")
                {
                    DtData.Rows.Clear();
                    DtData1.Rows.Clear();
                    DtData2.Rows.Clear();

                    dataGridView2.Rows.Clear();
                    SW.SWCntrlsClear(this);

                    GrdLaser.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    SW.SWGetUserLocation(MdlAuto.StrUserName, textBox4, textBox3);
                    CodeGen();
                    //textBox11.Text = "01/04/" + SW.AccountYear().Substring(0, 4);
                    //textBox10.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    FillGrid();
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
                textBox11.Text = "01/04/" + SW.AccountYear().Substring(0, 4);
                textBox10.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                textBox13.Clear();
                textBox12.Clear();
                FillGrid1();
               
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }      
        }

        private void textBox9_TextChanged(object sender, EventArgs e)
        {
            UpdateGridCalculations();
        }

        //private void UpdateGridCalculations()
        //{
        //    double multiplier = 0;
        //    // Try to parse textBox9. If it's empty or not a number, multiplier stays 0
        //    double.TryParse(textBox9.Text, out multiplier);

        //    foreach (DataGridViewRow row in dataGridView2.Rows)
        //    {
        //        // Check if the row is not the "new row" placeholder and has a value in Cell 3
        //        if (!row.IsNewRow && row.Cells[3].Value != null)
        //        {
        //            double norms = Convert.ToDouble(row.Cells[3].Value);
        //            double NCPB = Convert.ToDouble(row.Cells[5].Value);
        //            row.Cells[4].Value = multiplier / norms / NCPB;//multiplier * norms;
        //        }
        //    }
        //}
        private void UpdateGridCalculations()
        {
            double multiplier = 0;
            double.TryParse(textBox9.Text, out multiplier);

            double totalSum = 0; // Variable to hold the grand total

            foreach (DataGridViewRow row in dataGridView2.Rows)
            {
                if (!row.IsNewRow && row.Cells[3].Value != null && row.Cells[5].Value != null)
                {
                    double norms = Convert.ToDouble(row.Cells[3].Value);
                    double NCPB = Convert.ToDouble(row.Cells[5].Value);
                    double Qty = Convert.ToDouble(SW.SWGet_NameTwo("Quantity", "Tbl_bomdt", "partcode", textBox6.Text, "materialcode", Convert.ToString(row.Cells[7].Value)));

                    if (norms > 0 && NCPB > 0)
                    {
                        //// 1. Calculate for the individual row (Rounded Up)
                        //double sheetsNeeded = Math.Ceiling((multiplier / norms) / NCPB);
                        double sheetsNeeded = Math.Ceiling(((multiplier * Qty) / norms) / NCPB);
                        row.Cells[4].Value = sheetsNeeded;

                        // 2. Add this row's result to the total sum
                        totalSum += sheetsNeeded;
                    }
                    else
                    {
                        row.Cells[4].Value = 0;
                    }
                }
            }

            // 3. Update textBox14 with the total sum of all rows
            textBox14.Text = totalSum.ToString();
        }

        private void textBox11_Enter(object sender, EventArgs e)
        {
            try
            {
                if (textBox11.Text != "")
                {
                    if (textBox11.Text.Length < 10)
                    {
                        SW.IsDate(textBox11.Text);
                        textBox11.Text = "01/04/" + SW.AccountYear().Substring(0, 4);
                        textBox11.Focus();
                    }
                    else
                    {
                        if (textBox10.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(textBox10.Text), Convert.ToDateTime(textBox11.Text), "To Date") == false)
                            {
                                textBox10.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                                textBox10.Focus();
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

        private void textBox11_Leave(object sender, EventArgs e)
        {
            try
            {
                if (textBox11.Text != "")
                {
                    if (textBox11.Text.Length < 10)
                    {
                        SW.IsDate(textBox11.Text);
                        textBox11.Text = "01/04/" + SW.AccountYear().Substring(0, 4);
                        textBox11.Focus();
                    }
                    else
                    {
                        if (textBox10.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(textBox10.Text), Convert.ToDateTime(textBox11.Text), "To Date") == false)
                            {
                                textBox11.Text = "01/04/" + SW.AccountYear().Substring(0, 4);
                                textBox11.Focus();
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

        private void textBox11_KeyDown(object sender, KeyEventArgs e)
        {

        }

        private void textBox11_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, textBox11);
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

        private void dateTimePicker4_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                textBox11.Text = Convert.ToDateTime(dateTimePicker4.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void dateTimePicker4_Validated(object sender, EventArgs e)
        {

            try
            {
                if (textBox11.Text != "")
                {
                    if (textBox10.Text != "")
                    {
                        if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(textBox10.Text), Convert.ToDateTime(textBox11.Text), "To Date") == false)
                        {
                            textBox11.Text = "01/04/" + SW.AccountYear().Substring(0, 4);
                            textBox11.Focus();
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

        private void textBox10_Enter(object sender, EventArgs e)
        {
            try
            {
               
                if (textBox11.Text != "")
                {
                    if (textBox11.Text.Length < 10)
                    {
                        SW.IsDate(textBox11.Text);
                        textBox10.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        textBox10.Focus();
                    }
                    else
                    {
                        if (textBox10.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(textBox10.Text), Convert.ToDateTime(textBox11.Text), "To Date") == false)
                            {
                                textBox10.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                                textBox10.Focus();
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

        private void textBox10_Leave(object sender, EventArgs e)
        {
            try
            {
                if (textBox10.Text != "")
                {
                    if (textBox10.Text.Length < 10)
                    {
                        SW.IsDate(textBox10.Text);
                        textBox10.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        textBox10.Focus();
                    }
                    else
                    {
                        if (textBox10.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(textBox10.Text), Convert.ToDateTime(textBox11.Text), "To Date") == false)
                            {
                                textBox10.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                                textBox10.Focus();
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

        private void textBox10_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, textBox10);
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

        private void textBox10_TextChanged(object sender, EventArgs e)
        {
            try
            {
                DataTable DT = new DataTable();
                if (textBox11.Text != "")
                {
                    if (textBox10.Text != "")
                    {
                        if (SW.SWValidateDate(Convert.ToDateTime(textBox10.Text).ToString("MM/dd/yyyy")) == false)
                        {
                            textBox10.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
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

        private void dateTimePicker3_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                textBox10.Text = Convert.ToDateTime(dateTimePicker3.Text).ToString("dd/MM/yyyy");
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
                if (textBox10.Text != "")
                {
                    if (textBox11.Text != "")
                    {
                        if (SW.EntryDtChk("To Date", Convert.ToDateTime(textBox11.Text), Convert.ToDateTime(textBox10.Text), "From Date") == false)
                        {
                            textBox10.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                            textBox10.Focus();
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

        private void dataGridView1_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(dataGridView1);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void dataGridView1_Sorted(object sender, EventArgs e)
        {
            SW.SWRowHeaderNo(dataGridView1);
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {

        }

        private void button1_Click(object sender, EventArgs e)
        {
            textBox11.Text = "01/04/" + SW.AccountYear().Substring(0, 4);
            textBox10.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            textBox13.Clear();
            textBox12.Clear();
            FillGrid();
        }

        private void textBox13_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (textBox13.Text != "")
                {
                    //GrdSJobOrderEdit.Rows.Clear();
                    DataTable dt = new DataTable();
                    dt = BL.ShearingPlan(textBox13.Text, "SelectIndex", "", "", "");

                    if (dt.Rows.Count > 0)
                    {
                        dataGridView1.DataSource = dt;
                        SW.SWRowHeaderNo(dataGridView1);
                        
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

        private void dataGridView2_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void textBox15_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ProschNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingPlan");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void textBox15_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {

                    Callsearch("ProschNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingPlan");
                    FrmV.Show(this);
                    e.Handled = true;

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void textBox15_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {

                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("ProschNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingPlan");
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

        private void textBox15_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (textBox15.Text != "")
                {
                    //GrdSJobOrderEdit.Rows.Clear();
                    DataTable dt = new DataTable();

                    if (comboBox2.Text == "Shearing")
                    {
                    dt = BL.ShearingPlan(textBox15.Text, "SelectIndex1", "", "", "");
                    }
                    else
                    {
                         dt = BL.ShearingPlan(textBox15.Text, "SelectIndex2", "", "", "");
                    }

                    if (dt.Rows.Count > 0)
                    {
                        dataGridView1.DataSource = dt;
                        SW.SWRowHeaderNo(dataGridView1);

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

        private void comboBox1_SelectedIndexChanged(object sender, EventArgs e)
        {
            
        }

        private void comboBox1_SelectedIndexChanged_1(object sender, EventArgs e)
        {
            if (comboBox1.Text == "Laser")
            {
                GBLaser.BringToFront();
                GBLaser.Visible = true;
                dataGridView2.Visible = false;
               
                label22.Visible = true;
                TxtFromDate.Visible = true;
                DT1.Visible = true;
                label23.Visible = true;
                TxtTodate.Visible = true;
                DT2.Visible = true;
                BtnProcess.Visible = true;

                label4.Visible = false;
                textBox5.Visible = false;
                label10.Visible = false;
                
                label5.Visible = false;
                textBox6.Visible = false;
                
                label6.Visible = false;
                textBox8.Visible = false;
                dateTimePicker2.Visible = false;
                label8.Visible = false;
                
                label7.Visible = false;
                textBox9.Visible = false;

                label11.Visible = false;

                TxtFromDate.Clear();
                TxtTodate.Clear();

                if (tabControl1.SelectedTab == tabPage1)
                {
                    textBox1.Clear();
                    textBox2.Clear();
                    textBox3.Clear();
                    textBox4.Clear();
                }
            }
            else
            {
                GBLaser.SendToBack();
                GBLaser.Visible = false;
                dataGridView2.Visible = true;

                label22.Visible = false;
                TxtFromDate.Visible = false;
                DT1.Visible = false;
                label23.Visible = false;
                TxtTodate.Visible = false;
                DT2.Visible = false;
                BtnProcess.Visible = false;

                label4.Visible = true;
                textBox5.Visible = true;
                label10.Visible = true;

                label5.Visible = true;
                textBox6.Visible = true;

                label6.Visible = true;
                textBox8.Visible = true;
                dateTimePicker2.Visible = true;
                label8.Visible = true;

                label7.Visible = true;
                textBox9.Visible = true;
                label11.Visible = true;

                TxtFromDate.Clear();
                TxtTodate.Clear();

                if (tabControl1.SelectedTab == tabPage1)
                {
                    textBox1.Clear();
                    textBox2.Clear();
                    textBox3.Clear();
                    textBox4.Clear();
                }
            }
        }

        private void DT1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtFromDate.Text = Convert.ToDateTime(DT1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DT2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtTodate.Text = Convert.ToDateTime(DT2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DT2_Validating(object sender, CancelEventArgs e)
        {

            try
            {
                if (TxtTodate.Text != "")
                {
                    if (TxtFromDate.Text != "")
                    {
                        if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFromDate.Text), Convert.ToDateTime(TxtTodate.Text), "From Date") == false)
                        {
                            TxtTodate.Text = "";
                            TxtTodate.Focus();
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

        private void DT1_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtFromDate.Text != "")
                {
                    if (TxtTodate.Text != "")
                    {
                        if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTodate.Text), Convert.ToDateTime(TxtFromDate.Text), "To Date") == false)
                        {
                            TxtFromDate.Text = "";
                            TxtFromDate.Focus();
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

        private void TxtFromDate_Validated(object sender, EventArgs e)
        {
            if (TxtFromDate.Text != "")
            {
                if (SW.ValidateLeafYear(TxtFromDate) == false)
                {
                    if (TxtTodate.Text != "")
                    {
                        if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTodate.Text), Convert.ToDateTime(TxtFromDate.Text), "To Date") == false)
                        {
                            TxtFromDate.Clear();

                        }
                    }
                }
                else
                {
                    MessageBox.Show("Invalid Date");
                    TxtFromDate.Clear();
                }
            }
        }

        private void TxtTodate_Validated(object sender, EventArgs e)
        {

            if (TxtTodate.Text != "")
            {
                if (SW.ValidateLeafYear(TxtTodate) == false)
                {
                    if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFromDate.Text), Convert.ToDateTime(TxtTodate.Text), "From Date") == false)
                    {
                        TxtTodate.Clear();
                    }
                }

                else
                {
                    MessageBox.Show("Invalid Date");
                    TxtTodate.Clear();
                }
            }
        }

        private void TxtTodate_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.CheckDateKeypress(TxtTodate, e);
        }

        private void TxtFromDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.CheckDateKeypress(TxtFromDate, e);
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            if (TxtFromDate.Text == "" && TxtTodate.Text=="")
            {
                MessageBox.Show(" Please Select The Date");
                return;
            }
            else
            {

            Shearingplan1();
            }
        }

        private void Shearingplan1()
        {

            if (comboBox1.Text != "Laser")
            {
                MessageBox.Show(" Please Check Conversion Type");
                comboBox1.Focus();
                return;
            }
            else
            {
                DataTable Dt = BL.ShearingPlan("", "Laser", TxtFromDate.Text, TxtTodate.Text, "");

                if (Dt != null && Dt.Rows.Count > 0)
                {
                    GrdLaser.Rows.Clear();
                    double multiplier = Convert.ToDouble(string.IsNullOrEmpty(textBox9.Text) ? "0" : textBox9.Text);

                    for (int i = 0; i < Dt.Rows.Count; i++)
                    {
                        int rowIndex = GrdLaser.Rows.Add();
                        var row = Dt.Rows[i];


                        GrdLaser.Rows[rowIndex].Cells[0].Value = row["ProductionScheduleNo"].ToString();
                        GrdLaser.Rows[rowIndex].Cells[1].Value = row["FGPartNo"].ToString();
                        GrdLaser.Rows[rowIndex].Cells[2].Value = SW.SWGet_Name("ItemName", "tbl_itemhd", "itemcode", row["FGPartNo"].ToString()); //row["materialcode"];

                        // Now pulling directly from the DataTable - no extra DB call needed
                        GrdLaser.Rows[rowIndex].Cells[3].Value = SW.SWGet_Name("CustomerPartNo", "tbl_itemhd", "itemcode", row["FGPartNo"].ToString()); //row["Final_CustomerPartNo"].ToString();
                        GrdLaser.Rows[rowIndex].Cells[4].Value = Convert.ToDouble(row["SchQty"]);
                        GrdLaser.Rows[rowIndex].Cells[5].Value = Convert.ToDouble(row["ChilpPartQty"]);
                        GrdLaser.Rows[rowIndex].Cells[6].Value = Convert.ToDouble(row["NCPB"]);
                        GrdLaser.Rows[rowIndex].Cells[7].Value = row["MaterialCode"];
                        GrdLaser.Rows[rowIndex].Cells[8].Value = SW.SWGet_Name("ItemName", "tbl_itemhd", "itemcode", row["MaterialCode"].ToString()); //row["materialcode"];
                        GrdLaser.Rows[rowIndex].Cells[9].Value = SW.SWGet_Name("CustomerPartNo", "tbl_itemhd", "itemcode", row["MaterialCode"].ToString());
                        GrdLaser.Rows[rowIndex].Cells[10].Value = Convert.ToDouble(row["Thickness"]);

                        String Thickness = Convert.ToString(row["Thickness"]);

                        if (Convert.ToDouble(row["Thickness"])>0)
                        {
                        DataTable Dt1 = BL.ShearingPlan(Thickness, "SelectLaser", "", "", "");
                        DataGridViewComboBoxCell cell = GrdLaser.Rows[rowIndex].Cells[11] as DataGridViewComboBoxCell;

                        if (cell != null)
                        {
                            cell.Items.Clear();

                            foreach (DataRow dr in Dt1.Rows)
                            {
                                string subGroup = dr[0].ToString().Trim();

                                if (!string.IsNullOrEmpty(subGroup))
                                {
                                    if (!cell.Items.Contains(subGroup))
                                    {
                                        cell.Items.Add(subGroup);
                                    }
                                }
                            }
                        }
                        }

                        //GrdLaser.Rows[rowIndex].Cells[11].Value = row["ItemCode"];
                       // GrdLaser.Rows[rowIndex].Cells[12].Value = SW.SWGet_Name("ItemName", "tbl_itemhd", "itemcode", row["ItemCode"].ToString()); //row["materialcode"];
                       // GrdLaser.Rows[rowIndex].Cells[13].Value = SW.SWGet_Name("CustomerPartNo", "tbl_itemhd", "itemcode", row["ItemCode"].ToString());

                        GrdLaser.Rows[rowIndex].Cells[14].Value = Convert.ToDouble(row["Norms"]);

                        GrdLaser.Rows[rowIndex].Cells[18].Value = row["ProductionScheduleDate"].ToString();

                        GrdLaser.Rows[rowIndex].Cells[17].Value = row["DrawingNoPath"].ToString();

                        String Laser = Convert.ToString(row["ChkLaser"]);
                        if (Laser == "1")
                        {
                            GrdLaser.Rows[rowIndex].Cells[15].Value = "Laser";
                        }


                    }

                    SW.SWGridColor(GrdLaser);
                    SW.SWRowHeaderNo(GrdLaser);
                    // After loading, run the calculation once in case textBox9 already has a value
                   // UpdateGridCalculations();
                }
            }
        }

        private void GrdLaser_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            //if (e.RowIndex >= 0 && e.ColumnIndex == 16)
            //{
            //    //PnlUpload.Visible = true;
            //    //PnlUpload.BringToFront();

            //    UploadRow = e.RowIndex;
            //    TxtCert1.Text = "";

            //    PnlUpload.Visible = true;
            //    PnlUpload.BringToFront();
            //}

            if (e.RowIndex >= 0 && e.ColumnIndex == 16)
            {
                UploadRow = e.RowIndex;

                PnlUpload.Visible = true;
                PnlUpload.BringToFront();

                // 17th column file path
                if (GrdLaser.Rows[e.RowIndex].Cells[17].Value != null &&
                    Convert.ToString(GrdLaser.Rows[e.RowIndex].Cells[17].Value) != "")
                {
                    TxtCert1.Text = Convert.ToString(GrdLaser.Rows[e.RowIndex].Cells[17].Value);
                }
                else
                {
                    TxtCert1.Clear();
                }
            }
        }

        private void BtnBrowse1_Click(object sender, EventArgs e)
        {
            //if (textBox1.Text != "")
            //{
            //    OpenFileDialog ofd = new OpenFileDialog();

            //    ofd.Title = "Select File";
            //    ofd.Filter = "Supported Files|*.dwg;*.dwf;*.png;*.jpg;*.jpeg;*.pdf";

            //    if (ofd.ShowDialog() == DialogResult.OK)
            //    {
            //        string filePath = ofd.FileName;

            //        TxtCert1.Text = filePath;

            //        FileExtension = Path.GetExtension(filePath);

            //        MessageBox.Show("File Selected Successfully");
            //    }
            //}

            OpenFileDialog ofd = new OpenFileDialog();

            ofd.Title = "Select File";
           // ofd.Filter = "Supported Files|*.dwg;*.dwf;*.png;*.jpg;*.jpeg;*.pdf";
            ofd.Filter = "Supported Files|*.dwg;*.dxf;*.dwf;*.png;*.jpg;*.jpeg;*.pdf|All Files|*.*";

            if (ofd.ShowDialog() == DialogResult.OK)
            {
                TxtCert1.Text = ofd.FileName;
            }
        }

        private void BtnPreview1_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(textBox1.Text) != "")
            {
                if (Convert.ToString(TxtCert1.Text) != "")
                {
                    DataSet DS = new DataSet();
                    DS = BL.Salessettingscreen("Selecthd", "");
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        if (Convert.ToString(DS.Tables[0].Rows[0]["AttchDoc"]) == "1")
                        {
                            if (Convert.ToString(TxtCert1.Text) != "")
                            {
                                string PAth = Convert.ToString(TxtCert1.Text);
                                string targetURL = "http:" + PAth;
                                System.Diagnostics.Process.Start(targetURL);
                                //System.Diagnostics.Process.Start(Convert.ToString(GrdFeasibilityRev.CurrentRow.Cells[4].Value));
                            }
                        }
                        else
                        {
                            System.Diagnostics.Process.Start(Convert.ToString(TxtCert1.Text));
                        }
                    }
                    else
                    {
                        System.Diagnostics.Process.Start(Convert.ToString(TxtCert1.Text));
                    }
                }
            }
        }

        private void BtnUpload_Click(object sender, EventArgs e)
        {
    //        //if (TxtCert1.Text != "")
    //        //{
    //        //    String Path = Convert.ToString(TxtCert1.Text);

    //        //    string prefix = textBox1.Text;      // CH001
    //        //    string baseNo = textBox3.Text;      // 00001
    //        //    string yearPart = textBox4.Text;    // 2025-2026

    //        //    string baseEntryNo = prefix + baseNo;   // CH00100001

               
    //        //    string entryNo = baseEntryNo + "/" + yearPart;
    //        //    string item = Convert.ToString(baseEntryNo + "/" + yearPart);
                
    //        //    //string ProduSchNo = Convert.ToString(row.Cells[0].Value);
    //        //    FileCopy(Path, item);
    //        //    TxtCert1.Text = Convert.ToString(UplodeFile);

    //        //}
          
    //        //MessageBox.Show("File Uploaded Successfully", SW.strCompanyName);
    //        //PnlUpload.Visible = false;
    //        //ColorCount += 1;


    //if (TxtCert1.Text != "" && UploadRow >= 0)
    //{
    //    string FilePath = TxtCert1.Text;

    //    string prefix = textBox1.Text;
    //    string baseNo = textBox3.Text;
    //    string yearPart = textBox4.Text;

    //    string Item = prefix + baseNo + "/" + yearPart;

    //    FileCopy(FilePath, Item);

    //    //Save uploaded file path in current row
    //    GrdLaser.Rows[UploadRow].Cells[16].Tag = UplodeFile;

    //    //Show uploaded status
    //    GrdLaser.Rows[UploadRow].Cells[16].Value = "Uploaded";

    //    MessageBox.Show("File Uploaded Successfully");

    //    TxtCert1.Clear();

    //    PnlUpload.Visible = false;
    //}

            //string prefix = textBox1.Text;
            //string baseNo = textBox3.Text;
            //string yearPart = textBox4.Text;

            //string item = prefix + baseNo + "/" + yearPart;

            if (TxtCert1.Text != "" && UploadRow >= 0)
            {
                string filepath = TxtCert1.Text;

                // Grid 0th column ScheduleNo
                string item = Convert.ToString(GrdLaser.Rows[UploadRow].Cells[0].Value);

                FileCopy(filepath, item);

                // Save uploaded file path in 17th column
                GrdLaser.Rows[UploadRow].Cells[17].Value = UplodeFile;

                TxtCert1.Clear();
                PnlUpload.Visible = false;

                MessageBox.Show("File Uploaded Successfully");
            }

 }

        private void FileCopy(string filepath, string Item)
        {
            try
            {
                if (string.IsNullOrEmpty(filepath))
                    return;

                // File Name
                string fileName = Item;
                fileName = fileName.Replace("/", "-");
                fileName = fileName.Replace("\\", "-");

                // Extension
                string extension = System.IO.Path.GetExtension(filepath);

                // Target Folder
                string targetPath = System.IO.Path.Combine(
                    System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", ""),
                    "Attached Documents",
                    "Nesting Diagram");

                // Create Folder
                if (!System.IO.Directory.Exists(targetPath))
                {
                    System.IO.Directory.CreateDirectory(targetPath);
                }

                // Destination File
                string destFile = System.IO.Path.Combine(targetPath, fileName + extension);

                // Delete old file
                if (System.IO.File.Exists(destFile))
                {
                    System.IO.File.Delete(destFile);
                }

                // Copy file
                System.IO.File.Copy(filepath, destFile, true);

                // Save uploaded path
                UplodeFile = destFile;

                //MessageBox.Show("File Copied Successfully\n" + destFile);
              //  MessageBox.Show("File Copied Successfully\n");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        //private void FileCopy(string filepath, string Item)
        //{
        //    try
        //    {
        //        DataSet DS = new DataSet();
        //        DS = BL.Salessettingscreen("Selecthd", "");
        //        int row = DS.Tables[0].Rows.Count;
        //        if (row > 0)
        //        {
        //            if (Convert.ToString(DS.Tables[0].Rows[0]["AttchDoc"]) == "1")
        //            {
        //                if (Convert.ToString(filepath) != "")
        //                {
        //                    string sp = filepath;
        //                    string[] sps;
        //                    sps = sp.Split(".".ToCharArray());
        //                    string fileName = Item;
        //                    fileName = fileName.Replace("/", "-");
        //                    string sourcePath = filepath;
        //                    string targetPath = MdlAuto.IMAGEPATH;
        //                    string sourceFile = System.IO.Path.Combine(sourcePath);
        //                    UplodeFile = System.IO.Path.Combine(sourcePath);
        //                    string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());
        //                    if (!System.IO.Directory.Exists(targetPath))
        //                    {
        //                        System.IO.Directory.CreateDirectory(targetPath);
        //                    }
        //                    UplodeFile = destFile;
        //                    string ExsitFile = MdlAuto.IMAGEPATH + fileName + "." + sps.Last();
        //                    string File = Path.GetFileName(ExsitFile);

        //                    if (File == fileName + "." + sps.Last())
        //                    {
        //                        try
        //                        {
        //                            System.IO.File.Delete(ExsitFile);
        //                        }
        //                        catch (IOException iox)
        //                        {
        //                            Console.WriteLine(iox.Message);
        //                        }
        //                    }
        //                    System.IO.File.Copy(sourceFile, destFile, true);
        //                }
        //            }
        //            else
        //            {
        //                if (Convert.ToString(filepath) != "")
        //                {
        //                    //string com = TxtLocationCode.Text + TxtInspNo.Text + '-' + TxtAccYear.Text;
        //                    string sp = filepath;
        //                    string[] sps;
        //                    sps = sp.Split(".".ToCharArray());
        //                    string fileName = Item;

        //                    string sourcePath = filepath;
        //                    string targetPath = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "\\Attached Documents\\Inspection";

        //                    string sourceFile = System.IO.Path.Combine(sourcePath);
        //                    UplodeFile = System.IO.Path.Combine(sourcePath);
        //                    string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

        //                    if (!System.IO.Directory.Exists(targetPath))
        //                    {
        //                        System.IO.Directory.CreateDirectory(targetPath);
        //                    }
        //                    UplodeFile = destFile;

        //                    string ExsitFile = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "\\Attached Documents\\Inspection\\" + fileName + "." + sps.Last();
        //                    string File = Path.GetFileName(ExsitFile);

        //                    if (File == fileName + "." + sps.Last())
        //                    {
        //                        try
        //                        {
        //                            System.IO.File.Delete(ExsitFile);
        //                        }
        //                        catch (IOException iox)
        //                        {
        //                            Console.WriteLine(iox.Message);
        //                        }
        //                    }
        //                    System.IO.File.Copy(sourceFile, destFile, true);
        //                }
        //            }
        //        }
        //        else
        //        {

        //            if (Convert.ToString(filepath) != "")
        //            {
        //                //string com = TxtLocationCode.Text + TxtInspNo.Text + '-' + TxtAccYear.Text;
        //                string sp = filepath;
        //                string[] sps;
        //                sps = sp.Split(".".ToCharArray());
        //                string fileName = Item;

        //                string sourcePath = filepath;
        //                string targetPath = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "\\Attached Documents\\Inspection";

        //                string sourceFile = System.IO.Path.Combine(sourcePath);
        //                UplodeFile = System.IO.Path.Combine(sourcePath);
        //                string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

        //                if (!System.IO.Directory.Exists(targetPath))
        //                {
        //                    System.IO.Directory.CreateDirectory(targetPath);
        //                }
        //                UplodeFile = destFile;

        //                string ExsitFile = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "\\Attached Documents\\Inspection\\" + fileName + "." + sps.Last();
        //                string File = Path.GetFileName(ExsitFile);

        //                if (File == fileName + "." + sps.Last())
        //                {
        //                    try
        //                    {
        //                        System.IO.File.Delete(ExsitFile);
        //                    }
        //                    catch (IOException iox)
        //                    {
        //                        Console.WriteLine(iox.Message);
        //                    }
        //                }
        //                System.IO.File.Copy(sourceFile, destFile, true);
        //            }
        //        }


        //    }
        //    catch (System.IO.IOException e)
        //    {
        //        Console.WriteLine(e.Message);
        //        return;
        //    }
        //}

        private void BtnUpCancel_Click(object sender, EventArgs e)
        {
            PnlUpload.Visible = false;
            TxtCert1.Clear();
        }

        private void comboBox2_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (comboBox2.Text != "")
                {
                    //GrdSJobOrderEdit.Rows.Clear();
                    DataTable dt = new DataTable();
                    if (comboBox2.Text == "Shearing")
                    {
                    dt = BL.ShearingPlan(comboBox2.Text, "SelectConvType", "", "", "");
                    }
                    else
                    {
                          dt = BL.ShearingPlan(comboBox2.Text, "SelectConvType1", "", "", "");
                    }

                    if (dt.Rows.Count > 0)
                    {
                        dataGridView1.DataSource = dt;
                        SW.SWRowHeaderNo(dataGridView1);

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

    }
}
