using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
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
using System.IO;
using System.Diagnostics;

namespace SWOT_MFG
{
    public partial class FrmCaliEntry : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        int IncNo;
        String StrAction, ErrorResult, TmpInc;
        DataTable DtData1 = new DataTable();
        DataTable DtData = new DataTable();
        DataTable DtAllocate = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        DataTable DtInsert = new DataTable();
        DataTable DtInsert1 = new DataTable();
        String UplodeFile = "";
        string FileExtension = "";
        string DrawingPath = "";
        SaveFileDialog sfd = new SaveFileDialog();
        String DueType = "";
        Double DueDay = 0.00;
        DataRow DRow1;
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;

        public FrmCaliEntry()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void FrmCaliEntry_Load(object sender, EventArgs e)
        {
            try
            {

                if (TxtLocationCode.Text == "")
                {
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                }


                GrdCaliEnt.ReadOnly = false;
                SW.SWGridColor(GrdCaliEnt);
                //SW.SWGridColor(GrdOperation);                           
                DTP1.Value = DateTime.Now;
                TxtEntryNo.Focus();
                SW.SWRowHeaderNo(GrdCaliEnt);
                SW.SWGridColor(GridReading);
                SW.SWRowHeaderNo(GridReading);
                //SW.SWRowHeaderNo(GrdOperation);
                SW.SetFunctionalrights("Quality", "Calibration Entry");
                SW.SWFormButtonStatus(this, "");

                DtData.Columns.Add(new DataColumn("EntryNo", typeof(String)));
                DtData.Columns.Add(new DataColumn("EntDate", typeof(String)));
                DtData.Columns.Add(new DataColumn("IncNo", typeof(int)));
                DtData.Columns.Add(new DataColumn("AccYear", typeof(String)));
                DtData.Columns.Add(new DataColumn("Type", typeof(String)));
                DtData.Columns.Add(new DataColumn("Code", typeof(String)));
                DtData.Columns.Add(new DataColumn("Name", typeof(String)));
                DtData.Columns.Add(new DataColumn("Range", typeof(String)));
                DtData.Columns.Add(new DataColumn("LeastCount", typeof(String)));
                DtData.Columns.Add(new DataColumn("CaliFrequency", typeof(String)));
                DtData.Columns.Add(new DataColumn("CaliDate", typeof(String)));
                DtData.Columns.Add(new DataColumn("CalibrateBy", typeof(String)));
                DtData.Columns.Add(new DataColumn("Error", typeof(String)));
                DtData.Columns.Add(new DataColumn("ReportNo", typeof(String)));
                DtData.Columns.Add(new DataColumn("DueDate", typeof(String)));
                DtData.Columns.Add(new DataColumn("Remarks", typeof(String)));
                DtData.Columns.Add(new DataColumn("RowNo", typeof(int)));
                DtData.Columns.Add(new DataColumn("UserId", typeof(String)));
                DtData.Columns.Add(new DataColumn("EntryDate", typeof(String)));
                DtData.Columns.Add(new DataColumn("LocationCode", typeof(String)));
                DtData.Columns.Add(new DataColumn("InstrumentForCalibration", typeof(String)));

                DtData.Columns.Add(new DataColumn("AcceptanceCriteriaGo", typeof(String)));
                DtData.Columns.Add(new DataColumn("AcceptanceCriteriaNoGo", typeof(String)));
                DtData.Columns.Add(new DataColumn("Wearlimit", typeof(String)));
                DtData.Columns.Add(new DataColumn("ActualGoSize", typeof(String)));
                DtData.Columns.Add(new DataColumn("ActualNoGoSize", typeof(String)));
                DtData.Columns.Add(new DataColumn("DataPath", typeof(String)));


                DtData1.Columns.Add(new DataColumn("Code", typeof(String)));
                DtData1.Columns.Add(new DataColumn("Name", typeof(String)));
                DtData1.Columns.Add(new DataColumn("Type", typeof(String)));
                DtData1.Columns.Add(new DataColumn("ActualValue", typeof(String)));
                DtData1.Columns.Add(new DataColumn("MeasuredValue", typeof(String)));
                DtData1.Columns.Add(new DataColumn("ObservedError", typeof(String)));
                DtData1.Columns.Add("SINO", typeof(int));
                DtData1.Columns.Add("RowNo", typeof(int));
                //  dataGridView1.Rows[1].Cells[7].Style.ForeColor = Color.Yellow;
                //if (Convert.ToString(GrdCaliEnt.CurrentRow.Cells[0].Value) == "Instrument")
                //{

                //    GrdCaliEnt.Columns[21].Visible = true;
                //}
                //else
                //{
                //    GrdCaliEnt.Columns[21].Visible = false;
                //}
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void FrmCaliEntry_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar == 13)
                {
                    SW.SWFormKeyPress(this, e.KeyChar);
                }
                SW.EscapeEvent(this, e);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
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
                    DeleteTable(TxtEntryNo.Text);
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                //IncNo = SW.SWGetMaxCode("Tbl_CaliEntry", "IncNo", "", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, "");
                IncNo = SW.SWGetMaxCode("Tbl_CaliEntry", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                TmpInc = "CE" + Convert.ToString(string.Format("{0:D5}", IncNo));
                TxtInc.Text = Convert.ToInt32(IncNo).ToString();
                TxtEntryNo.Text = TmpInc;
                TxtEntryDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());

            }
        }

        private void InsertTable(string FlagType)
        {
            if (StrAction == "Save")
            {
                CodeGen();
            }
            DataTable DtInsert = new DataTable();
            string com = TxtLocationCode.Text + TxtEntryNo.Text + '/' + TxtAccYear.Text;
            DtData.Rows.Clear();
            DtAllocate.Rows.Clear();
            DataRow DRow = null;

            for (int i = 0; i < GrdCaliEnt.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["EntryNo"] = Convert.ToString(com);
                DRow["EntDate"] = TxtEntryDate.Text;

                //if (StrAction == "Update")
                //{
                //    DRow["IncNo"] = TxtInc.Text;
                //}
                //else
                //{
                //    DRow["IncNo"] = IncNo;
                //}
                //DRow["AccYear"] = TxtAccYear.Text;
                //DRow["Type"] = Convert.ToString(GrdCaliEnt.Rows[i].Cells[0].Value);
                //DRow["Code"] = Convert.ToString(GrdCaliEnt.Rows[i].Cells[1].Value);
                //DRow["Name"] = Convert.ToString(GrdCaliEnt.Rows[i].Cells[2].Value);
                //DRow["Range"] = Convert.ToString(GrdCaliEnt.Rows[i].Cells[3].Value);
                //DRow["LeastCount"] = Convert.ToString(GrdCaliEnt.Rows[i].Cells[4].Value);
                //DRow["CaliFrequency"] = Convert.ToString(GrdCaliEnt.Rows[i].Cells[5].Value);
                //DRow["CaliDate"] = Convert.ToString(GrdCaliEnt.Rows[i].Cells[6].Value);
                //DRow["CalibrateBy"] = Convert.ToString(GrdCaliEnt.Rows[i].Cells[7].Value);
                //DRow["Error"] = Convert.ToString(GrdCaliEnt.Rows[i].Cells[8].Value);
                //DRow["ReportNo"] = Convert.ToString(GrdCaliEnt.Rows[i].Cells[9].Value);
                //DRow["DueDate"] = Convert.ToString(GrdCaliEnt.Rows[i].Cells[10].Value);
                //DRow["Remarks"] = Convert.ToString(GrdCaliEnt.Rows[i].Cells[11].Value);
                //DRow["InstrumentForCalibration"] = Convert.ToString(GrdCaliEnt.Rows[i].Cells[12].Value);
                //DRow["RowNo"] = Convert.ToInt32(i + 1);
                //DRow["UserId"] = SWOT_MFG.MdlAuto.StrUserName;
                //DRow["EntryDate"] = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                //DRow["LocationCode"] = TxtLocationCode.Text;



                DRow["AccYear"] = TxtAccYear.Text;
                DRow["Type"] = Convert.ToString(GrdCaliEnt.Rows[i].Cells[0].Value);
                DRow["Code"] = Convert.ToString(GrdCaliEnt.Rows[i].Cells[1].Value);
                DRow["Name"] = Convert.ToString(GrdCaliEnt.Rows[i].Cells[2].Value);
                DRow["Range"] = Convert.ToString(GrdCaliEnt.Rows[i].Cells[3].Value);
                DRow["AcceptanceCriteriaGo"] = Convert.ToString(GrdCaliEnt.Rows[i].Cells[4].Value);
                DRow["AcceptanceCriteriaNoGo"] = Convert.ToString(GrdCaliEnt.Rows[i].Cells[5].Value);
                DRow["Wearlimit"] = Convert.ToString(GrdCaliEnt.Rows[i].Cells[6].Value);

                DRow["LeastCount"] = Convert.ToString(GrdCaliEnt.Rows[i].Cells[7].Value);
                DRow["CaliFrequency"] = Convert.ToString(GrdCaliEnt.Rows[i].Cells[8].Value);
                DRow["CaliDate"] = Convert.ToString(GrdCaliEnt.Rows[i].Cells[9].Value);
                DRow["ActualGoSize"] = Convert.ToString(GrdCaliEnt.Rows[i].Cells[10].Value);
                DRow["ActualNoGoSize"] = Convert.ToString(GrdCaliEnt.Rows[i].Cells[11].Value);

                DRow["CalibrateBy"] = Convert.ToString(GrdCaliEnt.Rows[i].Cells[12].Value);
                DRow["Error"] = Convert.ToString(GrdCaliEnt.Rows[i].Cells[13].Value);
                DRow["ReportNo"] = Convert.ToString(GrdCaliEnt.Rows[i].Cells[14].Value);
                DRow["DueDate"] = Convert.ToString(GrdCaliEnt.Rows[i].Cells[15].Value);
                DRow["Remarks"] = Convert.ToString(GrdCaliEnt.Rows[i].Cells[16].Value);
                DRow["InstrumentForCalibration"] = Convert.ToString(GrdCaliEnt.Rows[i].Cells[17].Value);
                DRow["RowNo"] = Convert.ToInt32(i + 1);
                DRow["UserId"] = SWOT_MFG.MdlAuto.StrUserName;
                DRow["EntryDate"] = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                DRow["LocationCode"] = TxtLocationCode.Text;
                if (Convert.ToString(GrdCaliEnt.Rows[i].Cells[20].Value) != "")
                {
                    //String Path = Convert.ToString(GrdCaliEnt.Rows[i].Cells[20].Value);
                    //string item = Convert.ToString(GrdCaliEnt.Rows[i].Cells[1].Value).Trim();
                    //FileCopy(Path, item);

                    DRow["DataPath"] = Convert.ToString(GrdCaliEnt.Rows[i].Cells[20].Value);
                }
                // DRow["Path"] = Convert.ToString(GrdCaliEnt.Rows[i].Cells[20].Value);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }
            DtAllocate1 = DtData1;
            DtInsert = BL.CaliEntry(TxtLocationCode.Text + TxtEntryNo.Text + '/' + TxtAccYear.Text, FlagType, DtAllocate, TxtLocationCode.Text, TxtInc.Text, DtAllocate1);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWFormButtonStatus(this, StrAction);
                StrAction = "Save";
                SW.SetFunctionalrights("Quality", "Calibration Entry");
                BtnSubmit.Text = "&Submit";
                TxtEntryNo.ReadOnly = true;
                GrdCaliEnt.Rows.Clear();
                SW.SWCntrlsClear(this);
                if (TxtLocationCode.Text == "")
                {
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                }
                FillGrid();
                DTP1.Value = DateTime.Now;
                TxtEntryNo.Focus();
                DtData1.Rows.Clear();
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void DeleteTable(String SerialNo)
        {
            try
            {
                DataSet ds = new DataSet();
                ds = BL.CaliEntrySelect("Delete", SerialNo, "", "");
                ErrorResult = BL.checkErrorinDatatableDelete(DtInsert);
                if (ErrorResult == "No Error")
                {
                    MessageBox.Show("" + ds.Tables[0].Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                else
                {
                    MessageBox.Show("Error Result :" + ErrorResult.ToString());
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FileCopy1(string filepath, string Item)
        {
            try
            {



                if (Convert.ToString(filepath) != "")
                {
                    string com = TxtEntryNo.Text;
                    string sp = filepath;
                    string[] sps;
                    sps = sp.Split(".".ToCharArray());
                    //if (txtCustRev.Text == "")
                    //{
                    //    txtCustRev.Text = "0";
                    //}
                    string fileName = com + Convert.ToString(Convert.ToString(Item));
                    //       +FileExtension;
                    fileName = fileName.Replace("/", "-");
                    string sourcePath = filepath;
                    string targetPath = System.IO.Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().Location) + "\\CalibrationEntry";

                    string sourceFile = System.IO.Path.Combine(sourcePath);
                    UplodeFile = System.IO.Path.Combine(sourcePath);
                    string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                    if (!System.IO.Directory.Exists(targetPath))
                    {
                        System.IO.Directory.CreateDirectory(targetPath);
                    }
                    UplodeFile = destFile;
                    // flowgrid.Rows[i].Cells[18].Value = UplodeFile;
                    string ExsitFile = System.IO.Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().Location) + "\\CalibrationEntry\\" + fileName + "." + sps.Last();
                    string File = System.IO.Path.GetFileName(ExsitFile);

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

            }
            catch (System.IO.IOException e)
            {
                Console.WriteLine(e.Message);
                return;
            }
        }
        private void FrmCaliEntry_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAdmin", "Parent", "Customer Work Order", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "1";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAdmin", "Parent", "Customer Work Order", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp1 == "")
                {
                    MdlAuto.StrDelete = "0";
                }
                else
                {
                    MdlAuto.StrDelete = "1";
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public Boolean CheckDuedate()
        {
            for (int i = 0; i < GrdCaliEnt.Rows.Count - 1; i++)
            {
                if (GrdCaliEnt.Rows[i].Cells[10].Value.ToString() == "" || GrdCaliEnt.Rows[i].Cells[10].Value.ToString() == null)
                {
                    return false;
                }
            }
            return true;
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "CalibrationEntry":
                        string str = "select distinct EntryNo,EntDate from Tbl_CaliEntry where AccYear='" + SWOT_MFG.MdlAuto.StrAccYear + "'";
                        if (TxtItemCode.Text != "")
                        {
                            str = str + " " + "and" + " " + "Code=" + "'" + TxtItemCode.Text + "'";
                        }
                        SW.SWComSearch(str, "CalibrationEntry", "EntryNo", "EntDate", this, "where", "Entry No", "Ent Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    //case "Type":
                    //    if (Convert.ToString(GrdCaliEnt.CurrentRow.Cells[0].Value) == "Instrument")
                    //    {
                    //        SW.SWComSearch("select InstrumentCode,InstrumentName,Range,LeastCount,CaliFrqNo,CaliFrqType from Tbl_Instrument ", "Type", "InstrumentCode", "InstrumentName", this, "", "Instrument Code", "Instrument Name", "Asc", "Range", "Range", "LeastCount", "Least Count", "CaliFrqNo", "Calibration Frequency No", "CaliFrqType", "Calibration Frequency Type", "", "", "", 0, "");
                    //    }

                    //    else if (Convert.ToString(GrdCaliEnt.CurrentRow.Cells[0].Value) == "Gauge")
                    //    {
                    //        SW.SWComSearch("select GaugeCode,GaugeName,Specification,CaliFrqNo,CaliFrqType from Tbl_Gauge", "Type", "GaugeCode ", "GaugeName", this, "", "Gauge Code", "Gauge Name", "Asc", "Specification", "Specification", "CaliFrqNo", "Calibration Frequency", "CaliFrqType", "Calibration Frq Type", "", "", "", "", "", 0, "");
                    //    }
                    //    break;

                    case "Type":
                        if (Convert.ToString(GrdCaliEnt.CurrentRow.Cells[0].Value) == "Instrument")
                        {
                            SW.SWComSearch("select InstrumentCode,InstrumentName,Range,LeastCount,CaliFrqNo,CaliFrqType from Tbl_Instrument where InstrumentCode not in (select code from Tbl_CaliEntry where 1=1)", "Type", "InstrumentCode", "InstrumentName", this, "where", "Instrument Code", "Instrument Name", "Asc", "Range", "Range", "LeastCount", "Least Count", "CaliFrqNo", "Calibration Frequency No", "CaliFrqType", "Calibration Frequency Type", "", "", "", 0, "");
                        }

                        else if (Convert.ToString(GrdCaliEnt.CurrentRow.Cells[0].Value) == "Gauge")
                        {
                            SW.SWComSearch("select GaugeCode,GaugeName,Specification,CaliFrqNo,CaliFrqType from Tbl_Gauge where GaugeCode not in (select code from Tbl_CaliEntry where 1=1)", "Type", "GaugeCode ", "GaugeName", this, "where", "Gauge Code", "Gauge Name", "Asc", "Specification", "Specification", "CaliFrqNo", "Calibration Frequency", "CaliFrqType", "Calibration Frq Type", "", "", "", "", "", 0, "");
                        }
                        break;

                    case "Location":
                        //SW.SWComSearch("select distinct LocationCode,LocationName,StateName from Tbl_Location", "Location", "LocationCode", " LocationName", this, "", "Location Code", "Location Name", "ASC", "StateName", "State Name", "", "", "", "", "", "", "", "", "", 0, "");
                        String StrSql = "SELECT distinct A.LocationCode , B.LocationName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '" + MdlAuto.StrUserName + "'";
                        SW.SWComSearch(StrSql, "Location", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;


                    case "ItemCodeN":
                        string str1 = "select distinct Code,Name from Tbl_CaliEntry where AccYear='" + SWOT_MFG.MdlAuto.StrAccYear + "'";
                        if (TxtSEntryNo.Text != "")
                        {
                            str1 = str1 + " " + "and" + " " + "EntryNo=" + "'" + TxtSEntryNo.Text + "'";
                        }
                        SW.SWComSearch(str1, "ItemCodeN", "Code", "Name", this, "where", "Item Code", "Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                    case "CalibrationEntry":
                        TxtSEntryNo.Text = FrmView.listvar;
                        TxtSEntryNo.Focus();
                        break;

                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        TxtSEntryNo.Focus();
                        break;

                    case "ItemCodeN":
                        TxtItemCode.Text = FrmView.listvar;
                        TxtItemName.Text = FrmView.ListSubVar;
                        break;

                    case "Type":
                        if (SW.SWGridCheckReaptedTwo(GrdCaliEnt, Convert.ToString(GrdCaliEnt.CurrentRow.Cells[0].Value), FrmView.listvar, 0, 1))
                        {
                            GrdCaliEnt.CurrentRow.Cells[1].Value = FrmView.listvar;
                            GrdCaliEnt.CurrentRow.Cells[2].Value = FrmView.ListSubVar;
                            GrdCaliEnt.CurrentRow.Cells[3].Value = FrmView.ListSubVar1;

                            if (Convert.ToString(GrdCaliEnt.CurrentRow.Cells[0].Value) == "Instrument")
                            {
                                GrdCaliEnt.CurrentRow.Cells[7].Value = FrmView.ListSubVar2;
                                GrdCaliEnt.CurrentRow.Cells[8].Value = FrmView.ListSubVar3 + "-" + FrmView.ListSubVar4;
                                DueType = FrmView.ListSubVar4;
                                DueDay = Convert.ToDouble(FrmView.ListSubVar3);
                            }

                            else if (Convert.ToString(GrdCaliEnt.CurrentRow.Cells[0].Value) == "Gauge")
                            {
                                DataSet ds = new DataSet();
                                ds = BL.CaliEntrySelect("SelectGauge", FrmView.listvar, "", "");
                                GrdCaliEnt.CurrentRow.Cells[4].Value = ds.Tables[0].Rows[0]["AcceptGo"].ToString();
                                GrdCaliEnt.CurrentRow.Cells[5].Value = ds.Tables[0].Rows[0]["NoGo"].ToString();
                                GrdCaliEnt.CurrentRow.Cells[6].Value = ds.Tables[0].Rows[0]["Wearlimit"].ToString();

                                GrdCaliEnt.CurrentRow.Cells[8].Value = FrmView.ListSubVar2 + "-" + FrmView.ListSubVar3;
                                DueType = FrmView.ListSubVar3;
                                DueDay = Convert.ToDouble(FrmView.ListSubVar2);
                            }
                            GrdCaliEnt.CurrentRow.Cells[9].Selected = true;
                            GrdCaliEnt.CurrentCell = GrdCaliEnt.CurrentRow.Cells[9];
                        }
                        else
                        {
                            MessageBox.Show("This Type Code is Already Exist", SW.strCompanyName);
                        }
                        if (GrdCaliEnt.Focus())
                        {
                            if (Convert.ToString(GrdCaliEnt.CurrentRow.Cells[0].Value) == "Instrument")
                            {
                                CalculationIn(Convert.ToString(GrdCaliEnt.CurrentRow.Cells[1].Value));
                            }

                            else if (Convert.ToString(GrdCaliEnt.CurrentRow.Cells[0].Value) == "Gauge")
                            {
                                CalculationGa(Convert.ToString(GrdCaliEnt.CurrentRow.Cells[1].Value));
                            }

                            if (Convert.ToString(GrdCaliEnt.CurrentRow.Cells[9].Value) == "")
                            {
                                GrdCaliEnt.CurrentRow.Cells[15].Value = "";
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
        public void DisplayTabledt(String SerialNo, String FlagType)
        {
            try
            {

                DtData1 = BL.CaliEntrySelect1("Selectdt", SerialNo, "", "");

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayTable(String SerialNo, String FlagType)
        {
            try
            {
                GrdCaliEnt.Rows.Clear();
                //SqlConnection con;
                //con = SW.SwotConnection();
                DataSet ds = new DataSet();
                ds = BL.CaliEntrySelect("Select", SerialNo, "", "");
                int row = ds.Tables[0].Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        GrdCaliEnt.Rows.Add();
                        GrdCaliEnt.Rows[i].Cells[0].Value = ds.Tables[0].Rows[i]["Type"].ToString();
                        GrdCaliEnt.Rows[i].Cells[1].Value = ds.Tables[0].Rows[i]["Code"].ToString();
                        GrdCaliEnt.Rows[i].Cells[2].Value = ds.Tables[0].Rows[i]["Name"].ToString();
                        GrdCaliEnt.Rows[i].Cells[3].Value = ds.Tables[0].Rows[i]["Range"].ToString();



                        GrdCaliEnt.Rows[i].Cells[4].Value = ds.Tables[0].Rows[i]["AcceptanceCriteriaGo"].ToString();
                        GrdCaliEnt.Rows[i].Cells[5].Value = ds.Tables[0].Rows[i]["AcceptanceCriteriaNoGo"].ToString();
                        GrdCaliEnt.Rows[i].Cells[6].Value = ds.Tables[0].Rows[i]["Wearlimit"].ToString();
                        GrdCaliEnt.Rows[i].Cells[7].Value = ds.Tables[0].Rows[i]["LeastCount"].ToString();
                        GrdCaliEnt.Rows[i].Cells[8].Value = ds.Tables[0].Rows[i]["CaliFrequency"].ToString();
                        if (Convert.ToString(ds.Tables[0].Rows[i]["CaliDate"]) == "")
                        {
                            GrdCaliEnt.Rows[i].Cells[9].Value = "";
                        }
                        else
                        {
                            GrdCaliEnt.Rows[i].Cells[9].Value = Convert.ToDateTime(ds.Tables[0].Rows[i]["CaliDate"]).ToString("dd/MM/yyyy");
                        }
                        GrdCaliEnt.Rows[i].Cells[10].Value = ds.Tables[0].Rows[i]["ActualGoSize"].ToString();
                        GrdCaliEnt.Rows[i].Cells[11].Value = ds.Tables[0].Rows[i]["ActualNoGoSize"].ToString();

                        GrdCaliEnt.Rows[i].Cells[12].Value = ds.Tables[0].Rows[i]["CalibrateBy"].ToString();
                        GrdCaliEnt.Rows[i].Cells[13].Value = ds.Tables[0].Rows[i]["Error"].ToString();
                        GrdCaliEnt.Rows[i].Cells[14].Value = ds.Tables[0].Rows[i]["ReportNo"].ToString();
                        if (Convert.ToString(ds.Tables[0].Rows[i]["DueDate"]) == "")
                        {
                            GrdCaliEnt.Rows[i].Cells[15].Value = "";
                        }
                        else
                        {
                            GrdCaliEnt.Rows[i].Cells[15].Value = Convert.ToDateTime(ds.Tables[0].Rows[i]["DueDate"]).ToString("dd/MM/yyyy");
                        }
                        GrdCaliEnt.Rows[i].Cells[16].Value = ds.Tables[0].Rows[i]["Remarks"].ToString();
                        GrdCaliEnt.Rows[i].Cells[17].Value = ds.Tables[0].Rows[i]["InstrumentForCalibration"].ToString();
                        TxtLocationCode.Text = ds.Tables[0].Rows[i]["LocationCode"].ToString();
                        TxtLocationName.Text = SW.SWGetTblFld("LocationName", "Tbl_Location", "LocationCode", ds.Tables[0].Rows[i]["LocationCode"].ToString(), "", "", "", "");
                        TxtInc.Text = ds.Tables[0].Rows[i]["IncNo"].ToString();
                        GrdCaliEnt.Rows[i].Cells[20].Value = ds.Tables[0].Rows[i]["DataPath"].ToString();
                        if (Convert.ToString(GrdCaliEnt.Rows[i].Cells[0].Value) == "Instrument")
                        {

                            GrdCaliEnt.Columns[21].Visible = true;
                        }
                        else
                        {
                            GrdCaliEnt.Columns[21].Visible = false;
                        }
                    }
                }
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



        public void CalculationIn(String InstrumentCode)
        {
            try
            {
                SqlConnection con;
                con = SW.SwotConnection();
                DateTime CalibrationDate, DueDate;
                CalibrationDate = Convert.ToDateTime(GrdCaliEnt.CurrentRow.Cells[9].Value);
                DataSet ds = new DataSet();
                SqlDataAdapter sda = new SqlDataAdapter(" Select CaliFrqType,CaliFrqNo from Tbl_Instrument   where InstrumentCode='" + GrdCaliEnt.CurrentRow.Cells[1].Value + "' ", con);
                sda.Fill(ds, "Tbl_Instrument");
                int row = ds.Tables[0].Rows.Count;
                for (int i = 0; i < row; i++)
                {
                    if (ds.Tables[0].Rows[i]["CaliFrqType"].ToString() == "Months")
                    {
                        int No;
                        No = Convert.ToInt32(ds.Tables[0].Rows[i]["CaliFrqNo"].ToString());
                        DueDate = CalibrationDate.AddMonths(No);
                    }
                    else if (ds.Tables[0].Rows[i]["CaliFrqType"].ToString() == "Years")
                    {
                        int No;
                        No = Convert.ToInt32(ds.Tables[0].Rows[i]["CaliFrqNo"].ToString());
                        DueDate = CalibrationDate.AddYears(No);
                    }
                    else
                    {
                        int No;
                        No = Convert.ToInt32(ds.Tables[0].Rows[i]["CaliFrqNo"].ToString());
                        DueDate = CalibrationDate.AddDays(No);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void CalculationGa(String GaugeCode)
        {
            try
            {
                SqlConnection con;
                con = SW.SwotConnection();
                con.Open();
                DateTime CalibrationDate, DueDate;
                CalibrationDate = Convert.ToDateTime(GrdCaliEnt.CurrentRow.Cells[9].Value);
                DataSet ds = new DataSet();
                SqlDataAdapter sda = new SqlDataAdapter(" Select CaliFrqType,CaliFrqNo from Tbl_Gauge   where GaugeCode='" + GrdCaliEnt.CurrentRow.Cells[1].Value + "' ", con);
                sda.Fill(ds, "Tbl_Gauge");
                int row = ds.Tables[0].Rows.Count;
                for (int i = 0; i < row; i++)
                {
                    if (ds.Tables[0].Rows[i]["CaliFrqType"].ToString() == "Months")
                    {
                        int No1;
                        No1 = Convert.ToInt32(ds.Tables[0].Rows[i]["CaliFrqNo"].ToString());
                        DueDate = CalibrationDate.AddMonths(No1);
                    }
                    else if (ds.Tables[0].Rows[i]["CaliFrqType"].ToString() == "Years")
                    {
                        int No1;
                        No1 = Convert.ToInt32(ds.Tables[0].Rows[i]["CaliFrqNo"].ToString());
                        DueDate = CalibrationDate.AddYears(No1);
                    }
                    else
                    {
                        int No1;
                        No1 = Convert.ToInt32(ds.Tables[0].Rows[i]["CaliFrqNo"].ToString());
                        DueDate = CalibrationDate.AddDays(No1);
                    }
                }
            }
            catch (Exception ex)
            {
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

        private void FrmCaliEntry_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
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
                // GrdOperation.Rows.Clear();
                DataSet ds = new DataSet();
                ds = BL.CaliEntrySelect("Fill", MdlAuto.StrAccYear, CurrentPageIndex.ToString(), CmbPageSize.Text);
                //GrdOperation.DataSource = ds.Tables[0];
                int row = ds.Tables[0].Rows.Count;
                if (row > 0)
                {
                    GrdOperation.DataSource = ds.Tables[0];
                }
                else
                {
                    GrdOperation.DataSource = ds.Tables[0];
                    GrdOperation.Refresh();
                }
                /*for (int i = 0; i < row; i++)
              {
                  GrdOperation.DataSource = ds.Tables[0];
                GrdOperation.Rows.Add();
                  GrdOperation.Rows[i].Cells[0].Value = ds.Tables[0].Rows[i]["EntryNo"].ToString();
                  GrdOperation.Rows[i].Cells[1].Value = ds.Tables[0].Rows[i]["Code"].ToString();
                  GrdOperation.Rows[i].Cells[2].Value = ds.Tables[0].Rows[i]["Name"].ToString();
              }*/
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void FillGrid1()
        {
            try
            {
                //GrdOperation.Rows.Clear();
                DataSet ds = new DataSet();
                ds = BL.CaliEntrySelect("Fill1", MdlAuto.StrAccYear, "", "");
                int row = ds.Tables[0].Rows.Count;
                if (row > 0)
                {
                    GrdOperation.DataSource = ds.Tables[0];
                }
                else
                {
                    GrdOperation.DataSource = ds.Tables[0];
                    GrdOperation.Refresh();
                }
                /*  for (int i = 0; i < row; i++)
                  {
                      GrdOperation.DataSource = ds.Tables[0];
                     GrdOperation.Rows.Add();
                      GrdOperation.Rows[i].Cells[0].Value = ds.Tables[0].Rows[i]["EntryNo"].ToString();
                      GrdOperation.Rows[i].Cells[1].Value = ds.Tables[0].Rows[i]["Code"].ToString();
                      GrdOperation.Rows[i].Cells[2].Value = ds.Tables[0].Rows[i]["Name"].ToString(); 
                  }*/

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
                    StrAction = "Cancel";

                    SW.SetFunctionalrights("Quality", "Calibration Entry");
                    SW.SWFormButtonStatus(this, StrAction);
                    GrdCaliEnt.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    if (TxtLocationCode.Text == "")
                    {
                        SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    }
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    DTP1.Value = DateTime.Now;
                    FillGrid();
                    TxtEntryNo.Focus();
                    DtData1.Rows.Clear();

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
                    if (SW.ChkRepeatData("Tbl_CaliEntry", "EntryNo", TxtLocationCode.Text + TxtEntryNo.Text + "/" + TxtAccYear.Text))
                    {
                        StrAction = "Save";
                    }
                }
                else
                {
                    StrAction = "Update";
                }
                if (SW.SWGridValidate(GrdCaliEnt))
                {
                    if (MdlAuto.CompanyName == "SRI  ESWARI AUTO COMPONENTS (P) LTD")
                    {
                        if (SW.ValidateForm(this))
                        {
                            if (Convert.ToString(GrdCaliEnt.CurrentRow.Cells[0].Value) == "Gauge")
                            {
                                //double accepatance = Convert.ToDouble(GrdCaliEnt.Rows[GrdCaliEnt.CurrentRow.Index].Cells[4].Value.ToString());
                                double accepatance = 0.00;
                                //if (GrdCaliEnt.Rows[GrdCaliEnt.CurrentRow.Index].Cells[4].Value.ToString() != "")
                                //{
                                string accepatance1 = Convert.ToString(GrdCaliEnt.Rows[GrdCaliEnt.CurrentRow.Index].Cells[4].Value.ToString());                              
                                 string actual1 = Convert.ToString(GrdCaliEnt.Rows[GrdCaliEnt.CurrentRow.Index].Cells[10].Value.ToString());

                                 if (Convert.ToString(GrdCaliEnt.CurrentRow.Cells[10].Value) != "" && !actual1.Contains("/"))
                                 {
                                     double actual = Convert.ToDouble(GrdCaliEnt.Rows[GrdCaliEnt.CurrentRow.Index].Cells[10].Value.ToString());
                                     if (actual > accepatance)
                                     {
                                         MessageBox.Show("Do You want to save the rejected gauge");
                                         //Svalidate();
                                         // DtInsert1 = BL.gauge(Convert.ToString(GrdCaliEnt.Rows[GrdCaliEnt.CurrentRow.Index].Cells[1].Value.ToString()));
                                         ChangeRecord(StrAction);
                                     }
                                 }
                                 else
                                 {
                                     ChangeRecord(StrAction);
                                 }
                                
                                
                            }
                            else
                            {
                                if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    if (SW.ValidateForm(this))
                                    {
                                        ChangeRecord(StrAction);
                                    }
                                }
                            }
                            
                        }
                    }
                    else
                    {
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            if (SW.ValidateForm(this))
                            {
                                ChangeRecord(StrAction);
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

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSEntryNo.Clear();
                FillGrid1();
                TxtSEntryNo.Focus();
                TxtItemCode.Clear();
                TxtItemName.Clear();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void tbCalib_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (tbCalib.SelectedTab.Text == "Edit")
                {
                    // GrdCaliEnt.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    CmbPageSize.SelectedIndex = 0;
                    this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                    TxtPageNo.Text = "1";
                    FillGrid();


                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        GrdCaliEnt.Rows.Clear();
                        SW.SWCntrlsClear(this);
                        if (TxtLocationCode.Text == "")
                        {
                            SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                        }
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";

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

        private void GrdOperation_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {

        }

        private void GrdOperation_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                // SW.SWRowHeaderNo(GrdOperation);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdOperation_CellContentClick_2(object sender, DataGridViewCellEventArgs e)
        {
            /*  try
              {
                  if (Convert.ToString(GrdOperation.CurrentRow.Cells["EntryNo"].Value) != "" || Convert.ToString(GrdOperation.CurrentRow.Cells["EntryNo"].Value) != null)
                  {
                      if (GrdOperation.CurrentCell.ColumnIndex == 3)
                      {
                          //FrmCaliEntry_Activated("", e);
                          StrAction = "Update";
                          BtnSubmit.Text = "&Update";
                          TxtEntryNo.Text = Convert.ToString(GrdOperation.CurrentRow.Cells["EntryNo"].Value);
                          TxtEntryDate.Text = Convert.ToDateTime(SW.SWGet_Name("EntDate", "Tbl_CaliEntry", "EntryNo", TxtEntryNo.Text)).ToString("dd/MM/yyyy");
                          string sp = (Convert.ToString(GrdOperation.CurrentRow.Cells["EntryNo"].Value));
                          string[] sps;
                       
                          sps = sp.Split("/".ToCharArray());
                          TxtEntryNo.Text = sps[0].Substring(sps[0].Length - 7,7);
                         // TxtInc.Text = Convert.ToInt32(TxtEntryNo.Text).ToString();
                          TxtAccYear.Text = sps[1];
                          DisplayTable(sp, "FlagType");
                          tbCalib.SelectedTab = Add;
                          TxtEntryNo.Focus();
                      }
                      else if (GrdOperation.CurrentCell.ColumnIndex == 4)
                      {
                          //FrmCaliEntry_Activated("", e);
                          StrAction = "Delete";
                          TxtEntryNo.Text = Convert.ToString(GrdOperation.CurrentRow.Cells["EntryNo"].Value);
                          //if (MdlAuto.StrDelete == "1")
                          //{
                          //    MessageBox.Show("Delete not allow", CompanyName);
                          //    return;
                          //}
                          if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                          {
                              ChangeRecord(StrAction);
                              TxtSEntryNo.Clear();
                              FillGrid();                           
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

          private void GrdCaliEnt_RowsAdded_1(object sender, DataGridViewRowsAddedEventArgs e)
          {
              try
              {
                  SW.SWRowHeaderNo(GrdCaliEnt);
              }
              catch (Exception ex)
              {
                  MessageBox.Show(ex.Message.ToString());
              }*/
        }

        private void GrdCaliEnt_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdCaliEnt);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdCaliEnt_KeyDown_1(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.F2)
                {
                    if (GrdCaliEnt.RowCount > 1)
                    {
                        SW.STRowDelete(GrdCaliEnt);
                    }
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdCaliEnt.Rows.Insert(GrdCaliEnt.CurrentRow.Index, DataGrid);
                }
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdCaliEnt, 0, 13);
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdCaliEnt.CurrentCell.ColumnIndex == 1 && Convert.ToString(GrdCaliEnt.CurrentRow.Cells[0].Value) != "")
                    {
                        Callsearch("Type");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CalibrationEntry");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                SW.SWRowHeaderNo(GrdCaliEnt);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdCaliEnt_CellDoubleClick_1(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdCaliEnt.CurrentCell.ColumnIndex == 1 && Convert.ToString(GrdCaliEnt.CurrentRow.Cells[0].Value) != "")
                {
                    Callsearch("Type");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CalibrationEntry");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdCaliEnt_CellEnter_1(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdCaliEnt.CurrentCell.ColumnIndex == 1)
                {
                    LblHelp2.Visible = true;
                }
                if (GrdCaliEnt.RowCount > 1)
                {
                    LblDelRow.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                }
                LblInsRow.Visible = true;
                if (((BtnSubmit.Text == "&Update") && (GrdCaliEnt.CurrentCell.ColumnIndex == 0)))
                {
                    GrdCaliEnt.CurrentRow.Cells[0].ReadOnly = true;
                }
                else if (GrdCaliEnt.CurrentCell.ColumnIndex == 9 || GrdCaliEnt.CurrentCell.ColumnIndex == 12 || GrdCaliEnt.CurrentCell.ColumnIndex == 13 || GrdCaliEnt.CurrentCell.ColumnIndex == 14 || GrdCaliEnt.CurrentCell.ColumnIndex == 15 || GrdCaliEnt.CurrentCell.ColumnIndex == 16 || GrdCaliEnt.CurrentCell.ColumnIndex == 10 || GrdCaliEnt.CurrentCell.ColumnIndex == 11)
                {
                    if (Convert.ToString(GrdCaliEnt.CurrentRow.Cells[0].Value) == "Instrument")
                    {
                        CalculationIn(Convert.ToString(GrdCaliEnt.CurrentRow.Cells[1].Value));
                    }

                    else if (Convert.ToString(GrdCaliEnt.CurrentRow.Cells[0].Value) == "Gauge")
                    {
                        CalculationGa(Convert.ToString(GrdCaliEnt.CurrentRow.Cells[1].Value));
                    }

                    if (Convert.ToString(GrdCaliEnt.CurrentRow.Cells[9].Value) == "")
                    {
                        GrdCaliEnt.CurrentRow.Cells[10].Value = "";

                    }
                    if (Convert.ToString(GrdCaliEnt.CurrentRow.Cells[9].Value) != "")
                    {

                        if (MdlAuto.CompanyName == "SRI  ESWARI AUTO COMPONENTS (P) LTD")
                        {

                            if (Convert.ToString(GrdCaliEnt.CurrentRow.Cells[0].Value) == "Gauge")
                            {
                                string actual1 = Convert.ToString(GrdCaliEnt.Rows[GrdCaliEnt.CurrentRow.Index].Cells[10].Value.ToString());

                                if (Convert.ToString(GrdCaliEnt.CurrentRow.Cells[10].Value) != "" && !actual1.Contains("/"))
                                {
                                    String Code = Convert.ToString(GrdCaliEnt.Rows[GrdCaliEnt.CurrentRow.Index].Cells[1].Value.ToString());
                                    //double accepatance = Convert.ToDouble(GrdCaliEnt.Rows[GrdCaliEnt.CurrentRow.Index].Cells[4].Value.ToString());
                                    double accepatance = 0.00;
                                    //if (GrdCaliEnt.Rows[GrdCaliEnt.CurrentRow.Index].Cells[4].Value.ToString() != "")
                                    //{
                                    string accepatance1 = Convert.ToString(GrdCaliEnt.Rows[GrdCaliEnt.CurrentRow.Index].Cells[4].Value.ToString());
                                    double Wearlimit = Convert.ToDouble(GrdCaliEnt.Rows[GrdCaliEnt.CurrentRow.Index].Cells[6].Value.ToString());
                                    double actual = Convert.ToDouble(GrdCaliEnt.Rows[GrdCaliEnt.CurrentRow.Index].Cells[10].Value.ToString());
                                    double Range = 0, Range1 = 0, Range2 = 0;


                                    string Wearlimitrange = SW.SWGet_Name("WarlimitRange", "Tbl_Gauge", "GaugeCode", Code);
                                    if (Wearlimitrange == "+/-")
                                    {
                                        Range = accepatance - Wearlimit;
                                        Range1 = accepatance + Wearlimit;
                                        if (accepatance >= Range && accepatance <= Range1)
                                        {
                                            CalculateDueDays();
                                        }
                                        else
                                        {
                                            GrdCaliEnt.CurrentRow.Cells[15].Value = "";
                                        }
                                    }
                                    else if (Wearlimitrange == "+")
                                    {
                                        Range2 = accepatance + Wearlimit;
                                        if (accepatance >= actual && Range2 <= actual)
                                        {
                                            CalculateDueDays();
                                        }
                                        else
                                        {
                                            GrdCaliEnt.CurrentRow.Cells[15].Value = "";
                                        }
                                    }
                                    else
                                    {
                                        Range2 = accepatance - Wearlimit;
                                        if (Range2 <= actual && accepatance >= actual)
                                        {
                                            CalculateDueDays();
                                        }
                                        else
                                        {
                                            GrdCaliEnt.CurrentRow.Cells[15].Value = "";
                                        }
                                    }

                                }
                                else
                                {
                                    CalculateDueDays();
                                }
                            }
                            else
                            {
                                CalculateDueDays();
                            }
                        }
                        else
                        {
                            CalculateDueDays();
                        }
                        //CalculateDueDays();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdCaliEnt_CellLeave_1(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                LblHelp2.Visible = false;

                if (GrdCaliEnt.CurrentCell.ColumnIndex == 9 || GrdCaliEnt.CurrentCell.ColumnIndex == 12 || GrdCaliEnt.CurrentCell.ColumnIndex == 13 || GrdCaliEnt.CurrentCell.ColumnIndex == 14 || GrdCaliEnt.CurrentCell.ColumnIndex == 15 || GrdCaliEnt.CurrentCell.ColumnIndex == 16 || GrdCaliEnt.CurrentCell.ColumnIndex == 10 || GrdCaliEnt.CurrentCell.ColumnIndex == 11)
                {
                    if (Convert.ToString(GrdCaliEnt.CurrentRow.Cells[0].Value) == "Instrument")
                    {
                        CalculationIn(Convert.ToString(GrdCaliEnt.CurrentRow.Cells[1].Value));
                    }
                    else if (Convert.ToString(GrdCaliEnt.CurrentRow.Cells[0].Value) == "Gauge")
                    {
                        CalculationGa(Convert.ToString(GrdCaliEnt.CurrentRow.Cells[1].Value));
                    }
                    if (Convert.ToString(GrdCaliEnt.CurrentRow.Cells[9].Value) == "")
                    {
                        GrdCaliEnt.CurrentRow.Cells[10].Value = "";

                    }
                    if (Convert.ToString(GrdCaliEnt.CurrentRow.Cells[9].Value) != "")
                    {

                        if (MdlAuto.CompanyName == "SRI  ESWARI AUTO COMPONENTS (P) LTD")
                        {

                            if (Convert.ToString(GrdCaliEnt.CurrentRow.Cells[0].Value) == "Gauge")
                            {
                                string actual1 = Convert.ToString(GrdCaliEnt.Rows[GrdCaliEnt.CurrentRow.Index].Cells[10].Value.ToString());

                                if (Convert.ToString(GrdCaliEnt.CurrentRow.Cells[10].Value) != "" && !actual1.Contains("/"))
                                {
                                    String Code = Convert.ToString(GrdCaliEnt.Rows[GrdCaliEnt.CurrentRow.Index].Cells[1].Value.ToString());
                                    double accepatance = 0.00;
                                    //if (GrdCaliEnt.Rows[GrdCaliEnt.CurrentRow.Index].Cells[4].Value.ToString() != "")
                                    //{
                                   string accepatance1 = Convert.ToString(GrdCaliEnt.Rows[GrdCaliEnt.CurrentRow.Index].Cells[4].Value.ToString());
                                    //}
                                    //else
                                    //{
                                    //     accepatance = "";
                                    //}
                                    double Wearlimit = Convert.ToDouble(GrdCaliEnt.Rows[GrdCaliEnt.CurrentRow.Index].Cells[6].Value.ToString());
                                    double actual = Convert.ToDouble(GrdCaliEnt.Rows[GrdCaliEnt.CurrentRow.Index].Cells[10].Value.ToString());
                                    double Range = 0, Range1 = 0, Range2 = 0;


                                    string Wearlimitrange = SW.SWGet_Name("WarlimitRange", "Tbl_Gauge", "GaugeCode", Code);
                                    if (Wearlimitrange == "+/-")
                                    {
                                        Range = accepatance - Wearlimit;
                                        Range1 = accepatance + Wearlimit;
                                        if (accepatance >= Range && accepatance <= Range1)
                                        {
                                            CalculateDueDays();
                                        }
                                        else
                                        {
                                            GrdCaliEnt.CurrentRow.Cells[15].Value = "";
                                        }
                                    }
                                    else if (Wearlimitrange == "+")
                                    {
                                        Range2 = accepatance + Wearlimit;
                                        if (accepatance >= actual && Range2 <= actual)
                                        {
                                            CalculateDueDays();
                                        }
                                        else
                                        {
                                            GrdCaliEnt.CurrentRow.Cells[15].Value = "";
                                        }
                                    }
                                    else
                                    {
                                        Range2 = accepatance - Wearlimit;
                                        if (Range2 <= actual && accepatance >= actual)
                                        {
                                            CalculateDueDays();
                                        }
                                        else
                                        {
                                            GrdCaliEnt.CurrentRow.Cells[15].Value = "";
                                        }
                                    }

                                }
                                else
                                {
                                    CalculateDueDays();
                                }
                            }
                            else
                            {
                                CalculateDueDays();
                            }
                        }
                        else
                        {
                            CalculateDueDays();
                        }
                        //CalculateDueDays();
                    }
                }
                if (GrdCaliEnt.RowCount > 1)
                {
                    LblDelRow.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                }
                LblInsRow.Visible = false;
                //if (GrdCaliEnt.CurrentCell.ColumnIndex == 0)
                //{
                if (Convert.ToString(GrdCaliEnt.CurrentRow.Cells[0].Value) == "Instrument")
                {

                    GrdCaliEnt.Columns[21].Visible = true;
                }
                else
                {
                    GrdCaliEnt.Columns[21].Visible = false;
                }
               // if (MdlAuto.CompanyName == "SRI  ESWARI AUTO COMPONENTS (P) LTD")
               // {
               //if (Convert.ToString(GrdCaliEnt.CurrentRow.Cells[6].Value) != "")
               //     {
               //       //  Svalidate();
               //     }
               // }
               

                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP1_ValueChanged_1(object sender, EventArgs e)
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

        private void GrdCaliEnt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (GrdCaliEnt.CurrentCell.ColumnIndex == 1 && Convert.ToString(GrdCaliEnt.CurrentRow.Cells[0].Value) != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                    {
                        Callsearch("Type");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CalibrationEntry");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.Handled = true;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CalibrationEntry");
                    FrmV.ShowDialog(this);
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

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyCode != Keys.Escape)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Location");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CalibrationEntry");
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CalibrationEntry");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            try
            {
                lblHp1.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            try
            {
                lblHp1.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEntryDate_Enter(object sender, EventArgs e)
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

        private void TxtEntryDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                //int keyascii = 0;
                //keyascii = Convert.ToInt32(e.KeyChar);
                //if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                //{
                //    if (SW.SWDateChar(keyascii) != 0)
                //    {
                //        e.Handled = true;
                //        SW.SWDate(keyascii, TxtEntryDate);
                //    }

                //    else
                //    {
                //        e.Handled = true;
                //    }
                //}
                //else
                //{
                //    e.Handled = false;
                //}
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEntryDate_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                LblDate.Visible = false;
                if (TxtEntryDate.Text.Length < 10)
                {
                    SW.IsDate(TxtEntryDate.Text);
                    TxtEntryDate.Clear();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("CalibrationEntry");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CalibrationEntry");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("CalibrationEntry");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CalibrationEntry");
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("CalibrationEntry");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CalibrationEntry");
                    FrmV.Show(this);
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSEntryNo.Text != "")
                {
                    // GrdOperation.Rows.Clear();
                    DataSet ds = new DataSet();
                    ds = BL.CaliEntrySelect("Select", TxtSEntryNo.Text, "", "");
                    int row = ds.Tables[0].Rows.Count;
                    for (int i = 0; i < row; i++)
                    {
                        GrdOperation.DataSource = ds.Tables[0];
                        /* GrdOperation.Rows.Add();
                         GrdOperation.Rows[i].Cells[0].Value = ds.Tables[0].Rows[i]["EntryNo"].ToString();
                         GrdOperation.Rows[i].Cells[1].Value = ds.Tables[0].Rows[i]["Code"].ToString();
                         GrdOperation.Rows[i].Cells[2].Value = ds.Tables[0].Rows[i]["Name"].ToString();*/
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

        private void TxtSEntryNo_Enter(object sender, EventArgs e)
        {
            try
            {
                lblHp2.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryNo_Leave(object sender, EventArgs e)
        {
            try
            {
                lblHp2.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEntryDate_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void CalculateDueDays()
        {
            //for (int i = 0; i < GrdCaliEnt.RowCount - 1; i++)
            //{
            if (Convert.ToString(GrdCaliEnt.CurrentRow.Cells[9].Value) != "")
            {
                DateTime Due = Convert.ToDateTime(GrdCaliEnt.CurrentRow.Cells[9].Value);
                DateTime mm;
                if (Convert.ToString(GrdCaliEnt.CurrentRow.Cells[0].Value) == "Instrument")
                {
                    DueType = SW.SWGetTblFld("CaliFrqType", "Tbl_Instrument", "InstrumentCode", Convert.ToString(GrdCaliEnt.CurrentRow.Cells[1].Value), "", "", "", "");
                    DueDay = Convert.ToInt32(SW.SWGetTblFld("CaliFrqNo", "Tbl_Instrument", "InstrumentCode", Convert.ToString(GrdCaliEnt.CurrentRow.Cells[1].Value), "", "", "", ""));
                    //SW.SWComSearch("select InstrumentCode,InstrumentName,Range,LeastCount,CaliFrqNo,CaliFrqType from Tbl_Instrument ", "Type", "InstrumentCode", "InstrumentName", this, "", "Instrument Code", "Instrument Name", "Asc", "Range", "Range", "LeastCount", "Least Count", "CaliFrqNo", "Calibration Frequency No", "CaliFrqType", "Calibration Frequency Type", "", "", "", 0, "");
                }
                else if (Convert.ToString(GrdCaliEnt.CurrentRow.Cells[0].Value) == "Gauge")
                {
                    DueType = SW.SWGetTblFld("CaliFrqType", "Tbl_Gauge", "GaugeCode", Convert.ToString(GrdCaliEnt.CurrentRow.Cells[1].Value), "", "", "", "");
                    DueDay = Convert.ToInt32(SW.SWGetTblFld("CaliFrqNo", "Tbl_Gauge", "GaugeCode", Convert.ToString(GrdCaliEnt.CurrentRow.Cells[1].Value), "", "", "", ""));
                    //SW.SWComSearch("select GaugeCode,GaugeName,Specification,CaliFrqNo,CaliFrqType from Tbl_Gauge", "Type", "GaugeCode ", "GaugeName", this, "", "Gauge Code", "Gauge Name", "Asc", "Specification", "Specification", "CaliFrqNo", "Calibration Frequency", "CaliFrqType", "Calibration Frq Type", "", "", "", "", "", 0, "");
                }
                if (DueType == "Days")
                {
                    mm = Due.AddDays(DueDay);
                    GrdCaliEnt.CurrentRow.Cells[15].Value = mm.ToString("dd/MM/yyyy");
                }
                else if (DueType == "Months")
                {
                    int Due1 = Convert.ToInt32(DueDay);
                    mm = Due.AddMonths(Due1);
                    GrdCaliEnt.CurrentRow.Cells[15].Value = mm.ToString("dd/MM/yyyy");
                }
                else if (DueType == "Years")
                {
                    int Due2 = Convert.ToInt32(DueDay);
                    mm = Due.AddYears(Due2);
                    mm = mm.AddDays(-1);
                    GrdCaliEnt.CurrentRow.Cells[15].Value = mm.ToString("dd/MM/yyyy");
                }
            }
            //}
        }

        private void GrdOperation_Sorted(object sender, EventArgs e)
        {
            // SW.SWRowHeaderNo(GrdOperation);
        }

        private void TxtItemCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ItemCodeN");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CalibrationEntry");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_Enter(object sender, EventArgs e)
        {
            try
            {
                lblHp2.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ItemCodeN");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CalibrationEntry");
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ItemCodeN");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CalibrationEntry");
                    FrmV.Show(this);
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_Leave(object sender, EventArgs e)
        {
            try
            {
                lblHp2.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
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
                            string sp = filepath;
                            string[] sps;
                            sps = sp.Split(".".ToCharArray());
                            string fileName = Item;
                            fileName = fileName.Replace("/", "-");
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
                            string File = System.IO.Path.GetFileName(ExsitFile);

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
                    }
                    else
                    {
                        if (Convert.ToString(filepath) != "")
                        {
                            //string com = TxtLocationCode.Text + TxtInspNo.Text + '-' + TxtAccYear.Text;
                            string sp = filepath;
                            string[] sps;
                            sps = sp.Split(".".ToCharArray());
                            string fileName = Item;

                            string sourcePath = filepath;
                            string targetPath = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "\\Attached Documents\\CalibrationEntry";

                            string sourceFile = System.IO.Path.Combine(sourcePath);
                            UplodeFile = System.IO.Path.Combine(sourcePath);
                            string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                            if (!System.IO.Directory.Exists(targetPath))
                            {
                                System.IO.Directory.CreateDirectory(targetPath);
                            }
                            UplodeFile = destFile;

                            string ExsitFile = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "\\Attached Documents\\CalibrationEntry\\" + fileName + "." + sps.Last();
                            string File = System.IO.Path.GetFileName(ExsitFile);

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
                    }
                }
                else
                {

                    if (Convert.ToString(filepath) != "")
                    {
                        //string com = TxtLocationCode.Text + TxtInspNo.Text + '-' + TxtAccYear.Text;
                        string sp = filepath;
                        string[] sps;
                        sps = sp.Split(".".ToCharArray());
                        string fileName = Item;

                        string sourcePath = filepath;
                        string targetPath = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "\\Attached Documents\\CalibrationEntry";

                        string sourceFile = System.IO.Path.Combine(sourcePath);
                        UplodeFile = System.IO.Path.Combine(sourcePath);
                        string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                        if (!System.IO.Directory.Exists(targetPath))
                        {
                            System.IO.Directory.CreateDirectory(targetPath);
                        }
                        UplodeFile = destFile;

                        string ExsitFile = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "\\Attached Documents\\CalibrationEntry\\" + fileName + "." + sps.Last();
                        string File = System.IO.Path.GetFileName(ExsitFile);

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
                }
            }
            catch (System.IO.IOException e)
            {
                Console.WriteLine(e.Message);
                return;
            }
        }
        private void GrdCaliEnt_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdCaliEnt.CurrentCell.ColumnIndex == 18)
            {

                if (Convert.ToString(GrdCaliEnt.CurrentRow.Cells[0].Value) != "")
                {
                    DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
                    if (result == DialogResult.OK) // Test result.
                    {
                        string file = openFileDialog1.FileName;
                        String filename = DialogResult.ToString();
                        GrdCaliEnt.CurrentRow.Cells[20].Value = file;
                        FileExtension = System.IO.Path.GetExtension(Convert.ToString(GrdCaliEnt.CurrentRow.Cells[20].Value));
                        String Path = Convert.ToString(GrdCaliEnt.CurrentRow.Cells[20].Value);
                        string item = Convert.ToString(GrdCaliEnt.CurrentRow.Cells[1].Value);
                        FileCopy(Path, item);
                        GrdCaliEnt.CurrentRow.Cells[20].Value = UplodeFile;
                        if (MdlAuto.CompanyName == "")
                        {

                        }

                    }
                }
            }


            else if (GrdCaliEnt.CurrentCell.ColumnIndex == 19)
            {

                if (Convert.ToString(GrdCaliEnt.CurrentRow.Cells[0].Value) != "")
                {
                    //if (BtnSubmit.Text == "&Update")
                    //{
                    if (Convert.ToString(GrdCaliEnt.CurrentRow.Cells[20].Value) != "")
                    {
                        DataSet DS = new DataSet();
                        DS = BL.Salessettingscreen("Selecthd", "");
                        int row = DS.Tables[0].Rows.Count;
                        if (row > 0)
                        {
                            if (Convert.ToString(DS.Tables[0].Rows[0]["AttchDoc"]) == "1")
                            {
                                if (Convert.ToString(GrdCaliEnt.CurrentRow.Cells[20].Value) != "")
                                {
                                    string PAth = Convert.ToString(GrdCaliEnt.CurrentRow.Cells[20].Value);
                                    string targetURL = "http:" + PAth;
                                    System.Diagnostics.Process.Start(targetURL);
                                    //System.Diagnostics.Process.Start(Convert.ToString(GrdFeasibilityRev.CurrentRow.Cells[4].Value));
                                }
                            }
                            else
                            {
                                System.Diagnostics.Process.Start(Convert.ToString(GrdCaliEnt.CurrentRow.Cells[20].Value));
                            }
                        }
                        else
                        {
                            System.Diagnostics.Process.Start(Convert.ToString(GrdCaliEnt.CurrentRow.Cells[20].Value));
                        }

                    }
                    //   }
                }

            }
            if (Convert.ToString(GrdCaliEnt.CurrentRow.Cells[1].Value) != "")
            {
                if (GrdCaliEnt.CurrentCell.ColumnIndex == 21)
                {
                    TxtOpPartNo.Text = Convert.ToString(GrdCaliEnt.Rows[GrdCaliEnt.CurrentRow.Index].Cells[1].Value);
                    TxtOpPartName.Text = Convert.ToString(GrdCaliEnt.Rows[GrdCaliEnt.CurrentRow.Index].Cells[2].Value);
                    if (DtData1.Rows.Count >= 1)
                    {
                        FillInnerGrid(DtData1, "DtData1");
                    }
                    GrpBoxreading.Visible = true;
                    GrpBoxreading.BringToFront();
                }

            }

        }
        private void FillInnerGrid(DataTable DataTab, String st)
        {
            String str = null;
            str = DataTab.ToString();

            if (st == "DtData1")
            {

                int inti = 0;
                int intj = 0;
                intj = DataTab.Rows.Count;
                int intr = 0;
                intr = 0;
                GridReading.Rows.Clear();
                for (inti = 0; inti <= intj - 1; inti++)
                {
                    if ((DtData1.Rows[inti]["Code"].ToString() == TxtOpPartNo.Text))
                    {
                        GridReading.Rows.Add();
                        GridReading.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["Type"].ToString();
                        GridReading.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["ActualValue"].ToString();
                        GridReading.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["MeasuredValue"].ToString();
                        GridReading.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["ObservedError"].ToString();

                        intr += 1;
                    }

                }
            }
        }

        private void GrdOperation_MouseClick(object sender, MouseEventArgs e)
        {

            try
            {
                int selectedrow = GrdOperation.Row;
                if (GrdOperation.MouseRow > 0)
                {
                    if (Convert.ToString(GrdOperation[selectedrow, 1]) != "" || Convert.ToString(GrdOperation[selectedrow, 1]) != null)
                    {
                        if (GrdOperation.ColSel == 4)
                        {
                            //FrmCaliEntry_Activated("", e);
                            StrAction = "Update";
                            BtnSubmit.Text = "&Update";
                            TxtEntryNo.Text = Convert.ToString(GrdOperation[selectedrow, 1]);
                            TxtEntryDate.Text = Convert.ToDateTime(SW.SWGet_Name("EntDate", "Tbl_CaliEntry", "EntryNo", TxtEntryNo.Text)).ToString("dd/MM/yyyy");
                            string sp = (Convert.ToString(GrdOperation[selectedrow, 1]));
                            string[] sps;

                            sps = sp.Split("/".ToCharArray());
                            TxtEntryNo.Text = sps[0].Substring(sps[0].Length - 7, 7);
                            // TxtInc.Text = Convert.ToInt32(TxtEntryNo.Text).ToString();
                            TxtAccYear.Text = sps[1];
                            DisplayTable(sp, "FlagType");
                            DisplayTabledt(sp, "FlagType");
                            tbCalib.SelectedTab = Add;
                          //  Svalidate();
                            TxtEntryNo.Focus();
                        }
                        else if (GrdOperation.ColSel == 5)
                        {
                            //FrmCaliEntry_Activated("", e);
                            StrAction = "Delete";
                            TxtEntryNo.Text = Convert.ToString(GrdOperation[selectedrow, 1]);
                            //if (MdlAuto.StrDelete == "1")
                            //{
                            //    MessageBox.Show("Delete not allow", CompanyName);
                            //    return;
                            //}
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                                TxtSEntryNo.Clear();
                                FillGrid();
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
            if (GrdOperation.Rows.Count > 1)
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
                MessageBox.Show("PageNumber Should Not be Empty");
            }
        }

        private void TxtPageNo_Validated(object sender, EventArgs e)
        {
            if (Convert.ToDouble(GrdOperation.Rows.Count) > 2)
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
            DataSet ds = new DataSet();
            ds = BL.CaliEntrySelect("Fill1", MdlAuto.StrAccYear, "", "");
            int rowCount = ds.Tables[0].Rows.Count;
            this.TotalPage = rowCount / PageSize;
            if (rowCount % PageSize > 0) // if remainder is more than  zero 
            {
                this.TotalPage += 1;
            }
        }
        private void InnerDataDel5(DataTable DT1)
        {
            try
            {

                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        String PartCode = Convert.ToString(GrdCaliEnt.CurrentRow.Cells[1].Value);
                        ///String LayoutNo = Convert.ToString(GrdDespatch.CurrentRow.Cells["LayoutNo"].Value);

                        if ((DtData1.Rows[j - 1][0].ToString() == PartCode))
                        {
                            DtData1.Rows.Remove(DtData1.Rows[j - 1]);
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
        private void BtnOpOk_Click(object sender, EventArgs e)
        {
            InnerDataDel5(DtData1);
            for (int i = 0; i < GridReading.Rows.Count - 1; i++)
            {
                DRow1 = DtData1.NewRow();

                DRow1["Code"] = TxtOpPartNo.Text;
                DRow1["Name"] = TxtOpPartName.Text;
                DRow1["Type"] = GridReading.Rows[i].Cells[0].Value;
                DRow1["ActualValue"] = GridReading.Rows[i].Cells[1].Value;
                DRow1["MeasuredValue"] = GridReading.Rows[i].Cells[2].Value;
                DRow1["ObservedError"] = GridReading.Rows[i].Cells[3].Value;
                DRow1["RowNo"] = Convert.ToInt16(GrdCaliEnt.CurrentRow.Index + 1);
                DRow1["SINO"] = Convert.ToInt32(i) + 1;
                DtData1.Rows.Add(DRow1);
                DtAllocate1 = DtData1;
            }

            GrpBoxreading.Visible = false;
        }

        private void BtnOpCancel_Click(object sender, EventArgs e)
        {
            GrpBoxreading.Visible = false;
            GrpBoxreading.SendToBack();
        }

        private void GrdCaliEnt_CellFormatting(object sender, DataGridViewCellFormattingEventArgs e)
        {
            //if (Convert.ToString(GrdCaliEnt.CurrentRow.Cells[0].Value) !="")
            //{
            //if (Convert.ToString(GrdCaliEnt.CurrentRow.Cells[0].Value) == "Gauge")
            //{
            //    double accepatance1 = Convert.ToDouble(GrdCaliEnt.Rows[GrdCaliEnt.CurrentRow.Index].Cells[4].Value.ToString());
            //    double wearlimit1 = Convert.ToDouble(GrdCaliEnt.Rows[GrdCaliEnt.CurrentRow.Index].Cells[6].Value.ToString());

            //    if (wearlimit1 > accepatance1)
            //    {

            //        //Compare the value of second Column i.e. Column with Index 1.
            //        if (e.ColumnIndex == 1 && e.Value != null)
            //        {
            //            //Fetch the value of the second Column.


            //            //Apply Background color based on value.

            //            if (wearlimit1 > 0 && wearlimit1 > accepatance1)
            //            {
            //                e.CellStyle.BackColor = Color.Red;
            //            }
            //        }
            //    }


            //    }

            }

        //     public void  Svalidate()
        //{
              
        //            {
        //              if (Convert.ToString(GrdCaliEnt.CurrentRow.Cells[0].Value) == "Gauge")
        //                {
        //                    double accepatance = Convert.ToDouble(GrdCaliEnt.Rows[GrdCaliEnt.CurrentRow.Index].Cells[4].Value.ToString());
        //                    double wearlimit = Convert.ToDouble(GrdCaliEnt.Rows[GrdCaliEnt.CurrentRow.Index].Cells[6].Value.ToString());

        //                    if (wearlimit > accepatance)
        //                    {
        //                         GrdCaliEnt.Rows[GrdCaliEnt.CurrentRow.Index].Cells[6].Style.BackColor = Color.Red;         

                              
        //                    }
        //                }
            
        //}
        


        //}

        private void GrdCaliEnt_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            //if (Convert.ToString(GrdCaliEnt.CurrentRow.Cells[10].Value) != "")
            //{
            //    if (Convert.ToString(GrdCaliEnt.CurrentRow.Cells[9].Value) != "")
            //    {
            //        if (MdlAuto.CompanyName == "SRI  ESWARI AUTO COMPONENTS (P) LTD")
            //        {

            //            if (Convert.ToString(GrdCaliEnt.CurrentRow.Cells[0].Value) == "Gauge")
            //            {

            //                double accepatance = Convert.ToDouble(GrdCaliEnt.Rows[GrdCaliEnt.CurrentRow.Index].Cells[4].Value.ToString());
            //                double actual = Convert.ToDouble(GrdCaliEnt.Rows[GrdCaliEnt.CurrentRow.Index].Cells[10].Value.ToString());

            //                if (actual < accepatance)
            //                {
            //                    CalculateDueDays();

            //                }

            //            }
            //            else
            //            {
            //                CalculateDueDays();
            //            }
            //        }
            //        else
            //        {
            //            CalculateDueDays();
            //        }
            //    }


            //}

        }
    }
}
