using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.Globalization;
using C1.Win.C1FlexGrid;
using System.IO;


namespace SWOT_MFG
{
    public partial class FrmProcessNPDFlowChart : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction;
        string FileExtension = "";
        String FilePath = "";
        String UplodeFile = "";
        DataTable dt = new DataTable();
        DataTable DtData2 = new DataTable();
        DataTable DtAllocate2 = new DataTable();
        DataRow DRow2;
        int IncNo;
        int IncNo1;
        int i;
        string ErrorResult;
        public FrmProcessNPDFlowChart()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            TxtPreparedBy.Text = MdlAuto.StrUserName;
        }

        private void LblDetailsofRev_Click(object sender, EventArgs e)
        {

        }

        private void FrmProcessNPDFlowChart1_Load(object sender, EventArgs e)
        {
            try
            {
                //SW.SWGridColor(GrdProcessNPDFlowChart);
                SW.SWRowHeaderNoComp(GrdProcessNPDFlowChart);

                //SW.SWGridColor(GrdEditProcessNPDFlowChart);
                SW.SWRowHeaderNoComp(GrdEditProcessNPDFlowChart);


                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                CodeGen();
                FillGrid();
                TxtLocationCode.Focus();
                LblDrgRevNo.Visible = false;
                TxtDrgRevNo.Visible = false;
                LblDate.Visible = false;
                TxtRevDt.Visible = false;
                txtRevisionReason.Visible = false;
                lblRevReason.Visible = false;
                ChkRev.Visible = false;
                TxtPreparedBy.Text = MdlAuto.StrUserName;
                AutoCodeGen();

                DtData2.Columns.Add(new DataColumn("InnEntryNo", typeof(String)));
                DtData2.Columns.Add(new DataColumn("InnEntryDate", typeof(String)));
                DtData2.Columns.Add(new DataColumn("InnCustomerCode", typeof(String)));
                DtData2.Columns.Add(new DataColumn("InnCustomerName", typeof(String)));
                DtData2.Columns.Add(new DataColumn("InnPartNo", typeof(String)));
                DtData2.Columns.Add(new DataColumn("InnPartName", typeof(String)));
                DtData2.Columns.Add(new DataColumn("DocNo", typeof(String)));
                DtData2.Columns.Add(new DataColumn("DocName", typeof(String)));
                DtData2.Columns.Add(new DataColumn("DrawingPath", typeof(String)));
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                //BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmProcessNPDFlowChart1_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                if (e.CloseReason == CloseReason.TaskManagerClosing)
                {
                    SqlConnection con = SW.SwotConnection();
                    con.Open();
                    SqlCommand cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0 Where UserName='" + MdlAuto.StrUserName + "'", con);
                    SqlDataReader TheReader = cmd.ExecuteReader();
                    TheReader.Close();
                    con.Close();
                    Environment.Exit(0);
                }
                //e.Cancel = true;
                //BtnCancel_Click("Cancel", e);
                //SW.SWFormButtonStatus(this, "Exit");
                SW.SetFunctionalrights("NPD", "Process Flow Diagram");
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                // BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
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
                    SW.SWFormButtonStatus(this, StrAction);
                    GrdProcessNPDFlowChart.Rows.Count = 1;
                    GrdProcessNPDFlowChart.Rows.Count = 2;

                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    TxtLocationCode.Focus();
                    FillGrid();
                    TxtPreparedBy.Text = MdlAuto.StrUserName;
                    //pictureBox1.Image = null;
                   // CodeGen();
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
                    if (ChkRev.Checked == false)
                    {
                        MessageBox.Show("Please Tick the Revision Checkbox", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                        return;
                    }

                    if (TxtDrgRevNo.Text != "")
                    {
                        if (txtRevisionReason.Text == "")
                        {
                            MessageBox.Show("RevisionReason  should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                            txtRevisionReason.Focus();
                            return;
                        }
                    }
                }
                if (TxtLocationCode.Text == "")
                {
                    MessageBox.Show("Location should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtLocationCode.Focus();
                    return;
                }


                else
                {

                    if (SW.ValidateForm(this))
                    {
                        if (SW.SWFlxGridValidate(GrdProcessNPDFlowChart))
                        {
                            
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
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

        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {

                IncNo = SW.SWGetMaxCode("Tbl_NPDProcessFlowChartHd", "IncNo", "LocationCode", "AccYear", MdlAuto.StrAccYear, TxtLocationCode.Text);
                TxtEntryNo.Text = Convert.ToString(String.Format("{0:D5}", IncNo));
                TxtEntryDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                TxtAccYear.Text = MdlAuto.StrAccYear;

            }
        }


        private void AutoCodeGen()
        {
            if (BtnSubmit.Text == "&Submit" || BtnSubmit.Text == "&Update")
            {

                IncNo1 = SW.SWGetMaxCode("Tbl_NPDProcessFlowChartHd", "Rev", "LocationCode", "AccYear", MdlAuto.StrAccYear, TxtLocationCode.Text);
                TxtDrawing.Text = Convert.ToString(String.Format("{0:D1}", IncNo1));
                TxtEntryDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                TxtAccYear.Text = MdlAuto.StrAccYear;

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
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertTable(StrFlagtype);
            }
        }

        private void InsertTable(string FlagType)
        {

            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataTable DtData1 = new DataTable();
            DataTable DtAllocate1 = new DataTable();

            string Srevflag = "";
            if (ChkRev.Checked == true)
            {
                Srevflag = "1";
            }
            else
            {
                Srevflag = "0";
            }
            String com = TxtLocationCode.Text + "" + TxtEntryNo.Text + '/' + TxtAccYear.Text;
            DataRow DRow = null;
            DataRow DRow1 = null;
            DtData.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("ProcessNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("ProcessDescription", typeof(string)));
            DtData.Columns.Add(new DataColumn("IncomingSource", typeof(string)));
            DtData.Columns.Add(new DataColumn("ProcessFlowDiagram", typeof(string)));
            DtData.Columns.Add(new DataColumn("ProductCharacteristics", typeof(string)));
            DtData.Columns.Add(new DataColumn("ProcessCharacteristics", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINo", typeof(int)));

            for (int i = 0; i < GrdProcessNPDFlowChart.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["EntryNo"] = Convert.ToString(com);
                DRow["ProcessNo"] = Convert.ToString(GrdProcessNPDFlowChart[i + 1, 1]);
                DRow["ProcessDescription"] = Convert.ToString(GrdProcessNPDFlowChart[i + 1, 2]);
                DRow["IncomingSource"] = Convert.ToString(GrdProcessNPDFlowChart[i + 1, 3]);
                DRow["ProcessFlowDiagram"] = Convert.ToString(GrdProcessNPDFlowChart[i + 1, 4]);
                DRow["ProductCharacteristics"] = Convert.ToString(GrdProcessNPDFlowChart[i + 1, 5]);
                DRow["ProcessCharacteristics"] = Convert.ToString(GrdProcessNPDFlowChart[i + 1, 6]);
                DRow["SINo"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }


            DtData1.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData1.Columns.Add(new DataColumn("EntryDate", typeof(string)));
            DtData1.Columns.Add(new DataColumn("PartNo", typeof(string)));
            DtData1.Columns.Add(new DataColumn("PartName", typeof(string)));
            DtData1.Columns.Add(new DataColumn("CustomerName", typeof(string)));
            DtData1.Columns.Add(new DataColumn("DocRevNo", typeof(string)));
            DtData1.Columns.Add(new DataColumn("RevNo", typeof(string)));
            DtData1.Columns.Add(new DataColumn("RevDate", typeof(string)));
            DtData1.Columns.Add(new DataColumn("RevReason", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Remarks", typeof(string)));
            DtData1.Columns.Add(new DataColumn("UserId", typeof(string)));
            DtData1.Columns.Add(new DataColumn("AccYear", typeof(string)));
            DtData1.Columns.Add(new DataColumn("LocationCode", typeof(string)));
            DtData1.Columns.Add(new DataColumn("ProcessNo", typeof(string)));
            DtData1.Columns.Add(new DataColumn("ProcessDescription", typeof(string)));
            DtData1.Columns.Add(new DataColumn("ProcessFlowDiagram", typeof(string)));
            DtData1.Columns.Add(new DataColumn("ProductCharacteristics", typeof(string)));
            DtData1.Columns.Add(new DataColumn("ProcessCharacteristics", typeof(string)));
            DtData1.Columns.Add(new DataColumn("IncomingSource", typeof(string)));
            DtData1.Columns.Add(new DataColumn("ApprovedBy", typeof(string)));
            DtData1.Columns.Add(new DataColumn("PreparedBy", typeof(string)));
            DtData1.Columns.Add(new DataColumn("CustomerCode", typeof(string)));
            DtData1.Columns.Add(new DataColumn("SINO", typeof(int)));

            for (int i = 0; i < GrdProcessNPDFlowChart.Rows.Count - 1; i++)
            {
                DRow1 = DtData1.NewRow();
                DRow1["EntryNo"] = Convert.ToString(com);
                DRow1["EntryDate"] = TxtEntryDate.Text;
                DRow1["PartNo"] = TxtPartNo.Text;
                DRow1["PartName"] = TxtPartName.Text;
                DRow1["CustomerName"] = TxtCustomerName.Text;
                DRow1["DocRevNo"] = TxtDocRev.Text;
                DRow1["RevNo"] = TxtDrgRevNo.Text;
                DRow1["RevDate"] = TxtRevDt.Text;
                DRow1["RevReason"] = txtRevisionReason.Text;
                DRow1["Remarks"] = TxtRemarks.Text;
                DRow1["AccYear"] = TxtAccYear.Text;
                DRow1["LocationCode"] = TxtLocationCode.Text;
                DRow1["ApprovedBy"] = TxtApprovedBy.Text;
                DRow1["PreparedBy"] = TxtPreparedBy.Text;
                DRow1["CustomerCode"] = TxtCustomerCode.Text;
                DRow1["ProcessNo"] = Convert.ToString(GrdProcessNPDFlowChart[i + 1, 1]);
                DRow1["ProcessDescription"] = Convert.ToString(GrdProcessNPDFlowChart[i + 1, 2]);
                DRow1["IncomingSource"] = Convert.ToString(GrdProcessNPDFlowChart[i + 1, 3]);
                DRow1["ProcessFlowDiagram"] = Convert.ToString(GrdProcessNPDFlowChart[i + 1, 4]);
                DRow1["ProductCharacteristics"] = Convert.ToString(GrdProcessNPDFlowChart[i + 1, 5]);
                DRow1["ProcessCharacteristics"] = Convert.ToString(GrdProcessNPDFlowChart[i + 1, 6]);
                DRow1["SINo"] = Convert.ToInt32(i + 1);
                DtData1.Rows.Add(DRow1);
                DtAllocate1 = DtData1;
            }

            DtAllocate2 = DtData2;
            //string photo;
            //photo = TxtDrawing.Text;
            ////pictureBox1.ImageLocation = photo.ToString();
            ////pictureBox1.SizeMode = PictureBoxSizeMode.StretchImage;
            //string filename = photo;
            //byte[] ImageByte = System.IO.File.ReadAllBytes(filename);

            DtInsert = BL.ProcessNPDFlowChart(TxtLocationCode.Text + "" + TxtEntryNo.Text + '/' + TxtAccYear.Text, Convert.ToInt16(TxtEntryNo.Text), TxtAccYear.Text, TxtEntryDate.Text, TxtPartNo.Text, TxtPartName.Text, TxtCustomerCode.Text, TxtDrgRevNo.Text, TxtRemarks.Text, TxtApprovedBy.Text, TxtPreparedBy.Text,
                SWOT_MFG.MdlAuto.StrUserName, FlagType, DtAllocate, TxtLocationCode.Text, TxtRevDt.Text, TxtDocRev.Text, DtAllocate1, txtRevisionReason.Text, Srevflag,TxtCustomerName.Text,DtAllocate2,TxtDrawing.Text);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                GrdProcessNPDFlowChart.Rows.Count = 1;
                GrdProcessNPDFlowChart.Rows.Count = 2;
                TxtPreparedBy.Text = MdlAuto.StrUserName;
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtLocationCode.Focus();
                FillGrid();
               // CodeGen();
                LblDrgRevNo.Visible = false;
                TxtDrgRevNo.Visible = false;
                LblDate.Visible = false;
                TxtRevDt.Visible = false;
                txtRevisionReason.Visible = false;
                lblRevReason.Visible = false;
                ChkRev.Visible = false;
                TxtPreparedBy.Text = MdlAuto.StrUserName;
                label7.Visible = false;
                label1.Visible = false;
                ChkRev.Visible = false;
                //pictureBox1.ImageLocation = null;
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }


        private void FillGrid()
        {
            GrdEditProcessNPDFlowChart.Rows.Count = 1;
            DataSet DS = new DataSet();
            DS = BL.SelectProcessNPDFlowChart("", "EditFill");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdEditProcessNPDFlowChart.Rows.Add();
                    GrdEditProcessNPDFlowChart[i + 1, 1] = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                    GrdEditProcessNPDFlowChart[i + 1, 2] = DS.Tables[0].Rows[i]["PartNo"].ToString();
                    GrdEditProcessNPDFlowChart[i + 1, 3] = DS.Tables[0].Rows[i]["PartName"].ToString();
                    GrdEditProcessNPDFlowChart[i + 1, 4] = DS.Tables[0].Rows[i]["CustomerName"].ToString();
                  

                }
            }
            SW.SWRowHeaderNoComp(GrdEditProcessNPDFlowChart);
        }


        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Location":
                        SW.SWComSearch("select distinct LocationCode,LocationName from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Part":
                        SW.SWComSearch("Select distinct b.ItemCode,a.ItemName,b.CustomerCode,c.CustomerName from Tbl_ItemHd a,Tbl_NpdPartMaster b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and b.CustomerCode=c.CustomerCode and b.ItemCode not in (select distinct d.PartNo from Tbl_NPDProcessFlowChartHd d where b.ItemCode=d.PartNo)", "Part", "b.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerCode", "Customer Code", "c.CustomerName", "Customer Name", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "EditFlowChart":
                        SW.SWComSearch("select distinct EntryNo,PartNo,PartName,CustomerName from Tbl_NPDProcessFlowChartHd", "EditFlowChart", "EntryNo", "PartNo", this, "", "Entry No", "Part No", "Asc", "PartName", "Part Name", "CustomerName", "Customer", "", "", "", "", "", "", "", 0, "");
                        break;
                  
                    //case "Operation":
                    //    SW.SWComSearch("select Distinct OpNo,OpCode,OpCategory  from Tbl_FlowProcessDt", "Operation", "OpNo", "OpCode", this, "", "Operation No", "Operation Code", "Asc", "OpCategory", "Operation Category", "", "", "", "", "", "", "", "", "", 0, "");
                    //    break;
                    //case "CallCustomer":                        
                    //    SW.SWComSearch("select distinct CustomerCode,CustomerName from Tbl_Customer", "CallCustomer", "CustomerCode", "CustomerName", this, "", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //    break;
                    case "ApprovedBy":
                        SW.SWComSearch("select distinct EmployeeCode,EmployeeName from Tbl_EmployeeMaster ", "ApprovedBy", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "ProcessIdentified":
                        SW.SWComSearch("select distinct a.ProcessesIdentified from Tbl_EquipReqDt a,Tbl_NpdFeasibility b where a.EntryNo=b.EntryNo and b.PartNo='" + TxtPartNo.Text + "'", "ProcessIdentified", "a.ProcessesIdentified", "", this, "where", "Processes Identified", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                        break;

                    case "Part":
                        TxtPartNo.Text = FrmView.listvar;
                        TxtPartName.Text = FrmView.ListSubVar;
                        TxtCustomerCode.Text = FrmView.ListSubVar1;
                        TxtCustomerName.Text = FrmView.ListSubVar2;
                        break;
                    case "EditFlowChart":
                        TxtSEntryNo.Text = FrmView.listvar;

                        break;

                    case "ApprovedBy":
                        //FlexGrdNet.Rows.Add();
                        TxtApprovedBy.Text = FrmView.ListSubVar;
                        break;

                    case "ProcessIdentified":
                         DataSet DS = new DataSet();
                        int count = 0;
                        int RowCount = GrdProcessNPDFlowChart.RowSel;
                        if (SW.SWFlexGridCheckReapted(GrdProcessNPDFlowChart, FrmView.listvar, 2))
                        {
                            RowCount = GrdProcessNPDFlowChart.Rows.Count;
                            GrdProcessNPDFlowChart[RowCount - 1, 2] = FrmView.listvar;
                           // GrdProcessNPDFlowChart[RowCount - 1, 1] = 10;

                           //count += 10;

                            for (int i = 0; i < RowCount - 1; i++)
                            {

                                count += 10;
                                GrdProcessNPDFlowChart[RowCount - 1, 1] = count;
                            }
                  
                        }
                        else
                        {
                            MessageBox.Show("This Item Already Exists", SW.strCompanyName);
                        }

                       
                  
               
                        break;
                    //case "APPBY":
                    //    TxtApprovedBy.Text = FrmView.ListSubVar;
                    //    break;
                    //case "CallCustomer":
                    //    TxtCustomer.Text = FrmView.ListSubVar;
                    //    break;
                    //case "PreparedBy":
                    //    TxtPreparedBy.Text = FrmView.ListSubVar;
                    //    break;
        //            case "Operation":

        //                int RowCount = GrdProcessNPDFlowChart.RowCount;
        //                if ((GrdProcessNPDFlowChart.CurrentCell.RowIndex + 1) == RowCount)
        //                {
        //                    //if (SW.SWGridCheckReapted(GrdProcessNPDFlowChart, FrmView.listvar, 0))
        //                    //{
        //                        RowCount = GrdProcessNPDFlowChart.RowCount;
        //                        GrdProcessNPDFlowChart.Rows.Add();
        //                        GrdProcessNPDFlowChart.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
        //                        GrdProcessNPDFlowChart.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
        //                        GrdProcessNPDFlowChart.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar1;
        //                        GrdProcessNPDFlowChart.Rows[RowCount].Cells[0].Selected = true;
        //                        GrdProcessNPDFlowChart.CurrentCell = GrdProcessNPDFlowChart.Rows[RowCount].Cells[0];
        //                    }
        //                //    else
        //                //    {
        //                //        MessageBox.Show("This Operation Code Already Exist", SW.strCompanyName);
        //                //    }
        //                //}
        //                else
        //                {
        //                    if (SW.SWGridCheckReapted(GrdProcessNPDFlowChart, FrmView.listvar, 0))
        //                    {
        //                        GrdProcessNPDFlowChart.CurrentRow.Cells[0].Value = FrmView.listvar;
        //                        GrdProcessNPDFlowChart.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
        //                        GrdProcessNPDFlowChart.CurrentRow.Cells[2].Value = FrmView.ListSubVar1;
        //                        GrdProcessNPDFlowChart.CurrentRow.Cells[0].Selected = true;
        //                        GrdProcessNPDFlowChart.CurrentCell = GrdProcessNPDFlowChart.CurrentRow.Cells[0];
        //                    }
        //                    else
        //                    {
        //                        MessageBox.Show("This Part Code Already Exist", SW.strCompanyName);
        //                    }
        //                }
        //                break;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
                
            
           
        }


        public void DisplayHeaderTable(String EntryNo)
        {
            DataSet DS = new DataSet();
            DS = BL.SelectProcessNPDFlowChart(EntryNo, "SelectHd");
            if (DS.Tables[0].Rows.Count > 0)
            {
                TxtEntryDate.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["EntryDate"]).ToString("dd/MM/yyyy");
                TxtPartNo.Text = DS.Tables[0].Rows[0]["PartNo"].ToString();
                TxtPartName.Text = DS.Tables[0].Rows[0]["PartName"].ToString();
                TxtCustomerCode.Text = DS.Tables[0].Rows[0]["CustomerCode"].ToString();
                //TxtDrgRevNo.Text = DS.Tables[0].Rows[0]["RevNo"].ToString();
                TxtRemarks.Text = DS.Tables[0].Rows[0]["Remarks"].ToString();
                TxtDocRev.Text = DS.Tables[0].Rows[0]["DocRevNo"].ToString();
                //if (Convert.ToString(DS.Tables[0].Rows[0]["RevNo"]) == "1")
                //{
                //    ChkRev.Checked = true;
                //}
                //else
                //{
                //    ChkRev.Checked = false;
                //}
                txtRevisionReason.Text = DS.Tables[0].Rows[0]["RevisionReason"].ToString();
                //TxtDrawing.Text = DS.Tables[0].Rows[0]["DrawingPath"].ToString();
                TxtRevDt.Text = DS.Tables[0].Rows[0]["RevDate"].ToString();
                TxtApprovedBy.Text = DS.Tables[0].Rows[0]["ApprovedBy"].ToString();
                TxtPreparedBy.Text = DS.Tables[0].Rows[0]["PreparedBy"].ToString();
                TxtAccYear.Text = DS.Tables[0].Rows[0]["AccYear"].ToString();
                TxtLocationCode.Text = DS.Tables[0].Rows[0]["LocationCode"].ToString();
                TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                TxtCustomerName.Text = DS.Tables[0].Rows[0]["CustomerName"].ToString();
                //TxtDrawing.Text = DS.Tables[0].Rows[0]["Rev"].ToString();
                ChkRev.Visible = true;
                //MemoryStream ms = new MemoryStream((byte[])DS.Tables[0].Rows[0]["ImageByte"]);
                //pictureBox1.Image = new Bitmap(ms);
            }
        }

        

        public void DisplayDtTable(String EntryNo)
        {
            GrdProcessNPDFlowChart.Rows.Count = 1;
            DataSet DS = new DataSet();
            DS = BL.SelectProcessNPDFlowChart(EntryNo, "SelectDt");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdProcessNPDFlowChart.Rows.Add();
                    GrdProcessNPDFlowChart[i + 1, 1] = DS.Tables[0].Rows[i]["ProcessNo"].ToString();
                    GrdProcessNPDFlowChart[i + 1, 2] = DS.Tables[0].Rows[i]["ProcessDescription"].ToString();
                    GrdProcessNPDFlowChart[i + 1, 3] = DS.Tables[0].Rows[i]["IncomingSource"].ToString();
                    GrdProcessNPDFlowChart[i + 1, 4] = DS.Tables[0].Rows[i]["ProcessFlowDiagram"].ToString();
                    GrdProcessNPDFlowChart[i + 1, 5] = DS.Tables[0].Rows[i]["ProductCharacteristics"].ToString();
                    GrdProcessNPDFlowChart[i + 1, 6] = DS.Tables[0].Rows[i]["ProcessCharacteristics"].ToString();
           
                     }
            }
            SW.SWRowHeaderNoComp(GrdProcessNPDFlowChart);
        }

        public void DisplayDtTable2(String EntryNo)
        {

            DataSet DS = new DataSet();
            GrdPFD.RowCount = 1;
            DS = BL.SelectProcessNPDFlowChart(EntryNo, "Update");
            int row = dt.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i <= dt.Rows.Count - 1; i++)
                {
                    GrdPFD.Rows.Add();
                    TxtInnEntry.Text = dt.Rows[i]["InnEntryNo"].ToString();
                    TxtInnDate.Text = dt.Rows[i]["InnEntryDate"].ToString();
                    TxtInnCustCode.Text = dt.Rows[i]["InnCustomerCode"].ToString();
                    TxtInnCustName.Text = dt.Rows[i]["InnCustomerName"].ToString();
                    TxtInnPartCode.Text = dt.Rows[i]["InnPartNo"].ToString();
                    TxtInnPartName.Text = dt.Rows[i]["InnPartName"].ToString();
                    GrdPFD.Rows[i].Cells[0].Value = dt.Rows[i]["DocNo"].ToString();
                    GrdPFD.Rows[i].Cells[1].Value = dt.Rows[i]["DocName"].ToString();
                    GrdPFD.Rows[i].Cells[4].Value = dt.Rows[i]["DrawingPath"].ToString();
                    GrdPFD.Rows.Clear();

                }
            }
            SW.SWRowHeaderNo(GrdPFD);


        }


        //public void DisplayDtTable1(String EntryNo, String FlagType)
        //{
        //    //GrdCustEnq.Rows.Count = 2;
        //    try
        //    {
        //        DataSet DS = new DataSet();
        //        GrdProcessNPDFlowChart.Rows.Count = 1;
        //        DS = BL.SelectProcessNPDFlowChart(EntryNo, "Rev");
        //        int row = DS.Tables[0].Rows.Count;
        //        if (row > 0)
        //        {
        //            for (int i = 0; i < row; i++)
        //            {
        //                GrdProcessNPDFlowChart.Rows.Add();
        //                TxtInnEnq.Text = dt.Rows[i]["InnEnquiryNo"].ToString();
        //                TxtInnCustCode.Text = dt.Rows[i]["InnCustomerCode"].ToString();
        //                TxtInnCustName.Text = dt.Rows[i]["InnCustomerName"].ToString();
        //                TxtInnPartCode.Text = dt.Rows[i]["InnPartCode"].ToString();
        //                TxtInnPartName.Text = dt.Rows[i]["InnPartName"].ToString();
        //                GrdProcessNPDFlowChart[i + 1, 1] = DS.Tables[0].Rows[i]["ProcessNo"].ToString();
        //                GrdProcessNPDFlowChart[i + 1, 2] = DS.Tables[0].Rows[i]["ProcessDescription"].ToString();
        //                GrdProcessNPDFlowChart[i + 1, 3] = DS.Tables[0].Rows[i]["IncomingSource"].ToString();
        //                GrdProcessNPDFlowChart[i + 1, 4] = DS.Tables[0].Rows[i]["ProcessFlowDiagram"].ToString();
        //                GrdProcessNPDFlowChart[i + 1, 5] = DS.Tables[0].Rows[i]["ProductCharacteristics"].ToString();
        //                GrdProcessNPDFlowChart[i + 1, 6] = DS.Tables[0].Rows[i]["ProcessCharacteristics"].ToString();

        //                if (Convert.ToString(dt.Rows[0]["InnEnquiryDate"]) == "")
        //                {
        //                    TxtInnEnqDate.Text = "";
        //                }
        //                else
        //                {
        //                    TxtInnEnqDate.Text = (Convert.ToDateTime(dt.Rows[0]["InnEnquiryDate"]).ToString("dd/MM/yyyy"));
        //                }
        //            }
        //        }
        //        SW.SWRowHeaderNo(GrdCustEnq);
        //    }
        //    catch (Exception ex)
        //    {
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}
        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSEntryNo.Clear();
                FillGrid();
                TxtSEntryNo.Focus();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
            SW.SWRowHeaderNoComp(GrdEditProcessNPDFlowChart);
        }

        private void GrdEditProcessNPDFlowChart_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            //try
            //{
            //    if (Convert.ToString(GrdEditProcessNPDFlowChart.CurrentRow.Cells[0].Value) != "")
            //    {
            //        if (GrdEditProcessNPDFlowChart.CurrentCell.ColumnIndex == 4)
            //        {
            //            FrmProcessNPDFlowChart1_Activated("", e);
            //            StrAction = "Update";
            //            BtnSubmit.Text = "&Update";
            //            String[] Sps = Convert.ToString(GrdEditProcessNPDFlowChart.CurrentRow.Cells[0].Value).Split('/');
            //            TxtEntryNo.Text = Sps[0].Substring(Sps[0].Length - 5, 5);  
            //            DisplayHeaderTable(Convert.ToString(GrdEditProcessNPDFlowChart.CurrentRow.Cells[0].Value));
            //            DisplayDtTable(Convert.ToString(GrdEditProcessNPDFlowChart.CurrentRow.Cells[0].Value));
            //            TabFlowChart.SelectedTab = Add;

            //            SW.SWFormButtonStatus(this, "Update");
            //        }
            //        else if (GrdEditProcessNPDFlowChart.CurrentCell.ColumnIndex == 5)
            //        {
            //            //FrmProcessNPDFlowChart1_Activated("", e);
            //            //if (MdlAuto.StrDelete == "0")
            //            //{
            //            //    MessageBox.Show("Delete not allow", CompanyName);
            //            //    return;
            //            //}

            //            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
            //            {
            //                String StrDeleteErrorResult;
            //                DataTable DeleteDtData = new DataTable();
            //                DeleteDtData = BL.DeleteProcessNPDFlowChart(Convert.ToString(GrdEditProcessNPDFlowChart.CurrentRow.Cells[0].Value), "Delete");
            //                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
            //                if (StrDeleteErrorResult == "547")
            //                {
            //                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
            //                }
            //                else if (StrDeleteErrorResult == "No Error")
            //                {
            //                    MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
            //                    TxtEntryNo.Clear();
            //                    FillGrid();
            //                }
            //                else
            //                {
            //                    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
            //                }
            //            }
            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}  
        }

        private void GrdEditProcessNPDFlowChart_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNoComp(GrdEditProcessNPDFlowChart);
        }

        private void GrdEditProcessNPDFlowChart_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNoComp(GrdEditProcessNPDFlowChart);
        }

        private void GrdProcessNPDFlowChart_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNoComp(GrdProcessNPDFlowChart);
        }

        private void GrdProcessNPDFlowChart_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNoComp(GrdProcessNPDFlowChart);
        }

        private void FrmProcessNPDFlowChart1_KeyPress(object sender, KeyPressEventArgs e)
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmProcessNPDFlowChart1_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
             //   Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsTIS", "Parent", "Process Flow Chart", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
              //  Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsTIS", "Parent", "Process Flow Chart", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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

        private void GrdProcessNPDFlowChart_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (GrdProcessNPDFlowChart.Rows.Count > 1)
                {
                    SW.C1RowDelete(GrdProcessNPDFlowChart);
                    SW.SWRowHeaderNocomp(GrdProcessNPDFlowChart);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(GrdProcessNPDFlowChart);
                SW.SWRowHeaderNocomp(GrdProcessNPDFlowChart);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(GrdProcessNPDFlowChart, GrdProcessNPDFlowChart.Cols.Count, 13);
                SW.SWRowHeaderNocomp(GrdProcessNPDFlowChart);
            }
        }

        private void GrdProcessNPDFlowChart_Enter(object sender, EventArgs e)
        {
            LblInsertRow.Visible = true;
            LblDeltRow.Visible = true;
        }

        private void GrdProcessNPDFlowChart_Leave(object sender, EventArgs e)
        {
            LblInsertRow.Visible = false;
            LblDeltRow.Visible = false;
        }

        private void TabFlowChart_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {

                if (TabFlowChart.SelectedTab.Text == "Edit")
                {

                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    GrdProcessNPDFlowChart.Rows.Count = 1;
                    AutoCodeGen();
                    CodeGen();
                }
                else
                {
                    if (StrAction == "Cancel")
                    {

                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        GrdProcessNPDFlowChart.Rows.Count = 1;
                        GrdProcessNPDFlowChart.Rows.Count = 2;
                    }
                }
                CodeGen();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
            SW.SWRowHeaderNoComp(GrdEditProcessNPDFlowChart);
            
        }

        private void TxtPartNo_DoubleClick(object sender, EventArgs e)
        {
             try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    //if (TxtLocationCode.Text != "")
                    //{
                        Callsearch("Part");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this,"ProcessFlowDiagram");
                        FrmV.Show(this);
                   // }
                }
                //else
                //{
                //    MessageBox.Show("Location Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                //    TxtLocationCode.Focus();
                //    return;
                //}
                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        
        }

        private void TxtPartNo_Enter(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                   
                    LblF1Help.Visible = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartNo_Leave(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    TxtPartNo.ReadOnly = true;
                }
                else
                {
                    TxtPartNo.ReadOnly = true;
                }

                LblF1Help.Visible =false;
                //if (TxtPartNo.Text != "")
                //{
                //    if (BtnSubmit.Text == "&Submit")
                //    {
                //        if (SW.ChkRepeatData("Tbl_ProcessNPDFlowChartHd", "PartNo", TxtPartNo.Text) == false)
                //        {
                //            TxtPartNo.Text = "";
                //            TxtPartName.Text = "";
                //            TxtPartNo.Focus();
                //        }
                //    }
                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
           
        }

        private void TxtPartNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {


                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        //if (TxtLocationCode.Text != "")
                        //{
                            Callsearch("Part");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this,"ProcessFlowDiagram");
                            FrmV.ShowDialog(this);
                      //  }
                    }
                    //else
                    //{
                    //    MessageBox.Show("Location Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    //    TxtLocationCode.Focus();
                    //    return;
                    //}
                    
                }
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.F1 && e.KeyCode != Keys.Escape)
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        //if (TxtLocationCode.Text != "")
                        //{
                            Callsearch("Part");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this,"ProcessFlowDiagram");
                            FrmV.ShowDialog(this);
                       // }
                    }
                    //else
                    //{
                    //    MessageBox.Show("Location Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    //    TxtLocationCode.Focus();
                    //    return;
                    //}
                    
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSEntryNo.Text != "")
                {
                    GrdEditProcessNPDFlowChart.Rows.Count = 1;
                    DataSet DS = new DataSet();
                    string Search = Convert.ToString(TxtSEntryNo.Text);
                    DS = BL.SelectProcessNPDFlowChart(Search, "SelectHd");
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        for (int i = 0; i < row; i++)
                        {
                            GrdEditProcessNPDFlowChart.Rows.Add();
                            GrdEditProcessNPDFlowChart[i + 1, 1] = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                            GrdEditProcessNPDFlowChart[i + 1, 2] = DS.Tables[0].Rows[i]["PartNo"].ToString();
                            GrdEditProcessNPDFlowChart[i + 1, 3] = DS.Tables[0].Rows[i]["PartName"].ToString();
                            GrdEditProcessNPDFlowChart[i + 1, 4] = DS.Tables[0].Rows[i]["CustomerName"].ToString();
                           
                        }
                    }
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

                Callsearch("EditFlowChart");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this,"ProcessFlowDiagram");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryNo_Enter(object sender, EventArgs e)
        {
            try
            {

                LblHelp.Visible = true;

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryNo_Leave(object sender, EventArgs e)
        {
            try
            {

                LblHelp.Visible = true;

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {

                Callsearch("EditFlowChart");
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("EditFlowChart");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this,"ProcessFlowDiagram");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }

                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                Callsearch("EditFlowChart");
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("EditFlowChart");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this,"ProcessFlowDiagram");
                    FrmV.Show(this);
                }

                else
                {
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Dtp2_ValueChanged(object sender, EventArgs e)
        {
            TxtEntryDate.Text = Convert.ToDateTime((TxtEntryDate.Text)).ToString("dd/MM/yyyy");
        }
        

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            //try
            //{
            //    TxtDate.Text = Convert.ToDateTime(TxtDate.Text).ToString("dd/MM/yyyy");
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtRevNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            //SW.AllowNumeric(TxtRevNo, e);
        }

        private void TxtApprovedBy_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                
                    Callsearch("ApprovedBy");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProcessFlowDiagram");
                    FrmV.Show(this);

                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtApprovedBy_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("ApprovedBy");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProcessFlowDiagram");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtApprovedBy_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    Callsearch("APPBY");
            //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this,"ProcessFlowDiagram");
            //    FrmV.Show(this);
            //    e.Handled = true;
            //}
            //catch (Exception Ex)
            //{
            //    MessageBox.Show(Ex.Message.ToString());
            //}
        }

        private void TxtPreparedBy_DoubleClick(object sender, EventArgs e)
        {
            //try
            //{
            //    Callsearch("PreparedBy");
            //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this,"ProcessFlowDiagram");
            //    FrmV.Show(this);
            //}
            //catch (Exception Ex)
            //{
            //    MessageBox.Show(Ex.Message.ToString());
            //}
        }

        private void TxtPreparedBy_KeyDown(object sender, KeyEventArgs e)
        {

            try
            {
                int keyCode = (int)Keys.F1;
                //if ((int)e.KeyCode == keyCode)
                //{
                //    Callsearch("PreparedBy");
                //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this,"ProcessFlowDiagram");
                //    FrmV.Show(this);
                //}
                //else
                //{
                //    e.SuppressKeyPress = false;
                //}
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtPreparedBy_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    Callsearch("PreparedBy");
            //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this,"ProcessFlowDiagram");
            //    FrmV.Show(this);
            //    e.Handled = true;
            //}
            //catch (Exception Ex)
            //{
            //    MessageBox.Show(Ex.Message.ToString());
            //}
        }

        private void TxtApprovedBy_Enter(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    //label3.Visible = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtApprovedBy_Leave(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    TxtApprovedBy.ReadOnly = true;
                }
                else
                {
                    TxtApprovedBy.ReadOnly = true;
                }

                //label3.Visible = false;

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPreparedBy_Leave(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    TxtPreparedBy.ReadOnly = true;
                }
                else
                {
                    TxtPreparedBy.ReadOnly = true;
                }

                //label1.Visible = false;

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPreparedBy_Enter(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    //label1.Visible = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDrgRevNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.AllowNumeric(TxtDrgRevNo, e);
        }

      

        private void GrdProcessNPDFlowChart_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    if (GrdProcessNPDFlowChart.CurrentCell.ColumnIndex == 0)
            //    {
            //        Callsearch("Operation");
            //        if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            //        {
            //            Callsearch("Operation");
            //            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this,"ProcessFlowDiagram");
            //            FrmV.Show(this);
            //        }
            //    }
            //    else
            //    {
            //        e.Handled = true;
            //    }
            //    e.Handled = true;
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtCustomer_DoubleClick(object sender, EventArgs e)
        {

            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("CallCustomer");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this,"ProcessFlowDiagram");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        MessageBox.Show("Location Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                        TxtLocationCode.Focus();
                        return;
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                // BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustomer_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.F1 && e.KeyCode != Keys.Escape)
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        if (TxtLocationCode.Text != "")
                        {
                            Callsearch("CallCustomer");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this,"ProcessFlowDiagram");
                            FrmV.ShowDialog(this);
                        }
                        else
                        {
                            MessageBox.Show("Location Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                            TxtLocationCode.Focus();
                            return;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustomer_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {


                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        if (TxtLocationCode.Text != "")
                        {
                            Callsearch("CallCustomer");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this,"ProcessFlowDiagram");
                            FrmV.ShowDialog(this);
                        }
                        else
                        {
                            MessageBox.Show("Location Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                            TxtLocationCode.Focus();
                            return;
                        }
                    }
                }
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustomer_Enter(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    label7.Visible = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustomer_Leave(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    TxtCustomerCode.ReadOnly = true;
                }
                else
                {
                    TxtCustomerCode.ReadOnly = true;
                }

                label7.Visible = false;

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdProcessNPDFlowChart_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            //try
            //{
            //    if (GrdProcessNPDFlowChart.CurrentCell.ColumnIndex == 0)
            //    {
            //        Callsearch("Operation");
            //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this,"ProcessFlowDiagram");
            //        FrmV.Show(this);
            //    }
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void GrdProcessNPDFlowChart_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            //try
            //{
            //    if (GrdProcessNPDFlowChart.CurrentCell.ColumnIndex == 0)
            //    {
            //        LblHelp1.Visible = true;
            //    }
            //    if (GrdProcessNPDFlowChart.RowCount > 1)
            //    {
            //        LblDeltRow.Visible = true;
            //    }
            //    else
            //    {
            //        LblDeltRow.Visible = false;
            //    }
            //    LblInsertRow.Visible = true;
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void GrdProcessNPDFlowChart_KeyDown_1(object sender, KeyEventArgs e)
        {
            //try
            //{
            //    int keyCode = (int)Keys.F1;
            //    if (e.KeyCode == Keys.Enter)
            //    {
            //        e.SuppressKeyPress = true;
            //        SW.SWGridLastColRowGen(GrdProcessNPDFlowChart, 0, 13);
            //    }
            //    if ((int)e.KeyCode == keyCode)
            //    {
            //        if (GrdProcessNPDFlowChart.CurrentCell.ColumnIndex == 0)
            //        {
            //            Callsearch("Operation");
            //            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this,"ProcessFlowDiagram");
            //            FrmV.Show(this);
            //        }
            //        else
            //        {
            //            e.SuppressKeyPress = false;
            //        }
            //    }
            //    if (e.KeyCode == Keys.F2)
            //    {
            //        SW.STRowDelete(GrdProcessNPDFlowChart);
            //    }
            //    if (e.KeyCode == Keys.F3)
            //    {
            //        DataGridViewRow DataGrid = new DataGridViewRow();
            //        GrdProcessNPDFlowChart.Rows.Insert(GrdProcessNPDFlowChart.CurrentRow.Index, DataGrid);
            //    }
            //    SW.SWRowHeaderNo(GrdProcessNPDFlowChart);
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this,"ProcessFlowDiagram");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    label12.Visible = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this,"ProcessFlowDiagram");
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

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this,"ProcessFlowDiagram");
                        FrmV.Show(this);
                    }
                }
                else
                {
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    TxtLocationCode.ReadOnly = true;
                }
                else
                {
                    TxtLocationCode.ReadOnly = true;
                }

                label12.Visible = false;

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtPartNo_KeyUp(object sender, KeyEventArgs e)
        {

        }

        private void TxtDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    int keyascii = 0;
            //    keyascii = Convert.ToInt32(e.KeyChar);
            //    if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
            //    {
            //        if (SW.SWDateChar(keyascii) != 0)
            //        {
            //            SW.SWDate(keyascii, TxtDate);
            //            e.Handled = true;
            //        }
            //        else
            //        {
            //            e.Handled = true;
            //        }
            //    }
            //    else
            //    {
            //        e.Handled = false;
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtEntryDate_Validated(object sender, EventArgs e)
        {
            //if (TxtDate.Text.Length == 10)
            //{
            //    if (Convert.ToDateTime(TxtDate.Text) > SW.SWDateNow())
            //    {
            //        MessageBox.Show("Date should not be greater then current date", SW.strCompanyName);
                  
            //    }


            //}
        }

        private void TxtDate_Validated(object sender, EventArgs e)
        {
            //if (TxtDate.Text.Length == 10)
            //{
            //    if (Convert.ToDateTime(TxtDate.Text) > SW.SWDateNow())
            //    {
            //        MessageBox.Show("Date should not be greater then current date", SW.strCompanyName);
            //        TxtDate.Clear();
            //    }


            //}
        }

        
        private void dateTimePicker1_ValueChanged_1(object sender, EventArgs e)
        {
            TxtRevDt.Text = Convert.ToDateTime((TxtRevDt.Text)).ToString("dd/MM/yyyy");
        }

        private void GrdEditProcessNPDFlowChart_MouseClick(object sender, MouseEventArgs e)
        {
            
        }

        private void GrdProcessNPDFlowChart_KeyDown_2(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (GrdProcessNPDFlowChart.Rows.Count > 1)
                {
                    SW.C1RowDelete(GrdProcessNPDFlowChart);
                    SW.SWRowHeaderNocomp(GrdProcessNPDFlowChart);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(GrdProcessNPDFlowChart);
                SW.SWRowHeaderNocomp(GrdProcessNPDFlowChart);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(GrdProcessNPDFlowChart, GrdProcessNPDFlowChart.Cols.Count, 13);
                SW.SWRowHeaderNocomp(GrdProcessNPDFlowChart);
            }
        }

        private void GrdProcessNPDFlowChart_KeyDown_3(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (GrdProcessNPDFlowChart.Rows.Count > 1)
                {
                    SW.C1RowDelete(GrdProcessNPDFlowChart);
                    SW.SWRowHeaderNocomp(GrdProcessNPDFlowChart);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(GrdProcessNPDFlowChart);
                SW.SWRowHeaderNocomp(GrdProcessNPDFlowChart);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(GrdProcessNPDFlowChart, GrdProcessNPDFlowChart.Cols.Count, 13);
                SW.SWRowHeaderNocomp(GrdProcessNPDFlowChart);
            }
        }

        private void ChkRev_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkRev.Checked == true)
            {
                LblDrgRevNo.Visible = true;
                TxtDrgRevNo.Visible = true;
                LblDate.Visible = true;
                TxtRevDt.Visible = true;
                txtRevisionReason.Visible = true;
                lblRevReason.Visible = true;
                ChkRev.Visible = true;
                TxtPreparedBy.Text = MdlAuto.StrUserName;
                label7.Visible = true;
                label1.Visible = true;
                int count = 0;
                SqlConnection con;
                con = SW.SwotConnection();
                con.Open();
                DataSet DS = new DataSet();
                SqlDataAdapter SDA = new SqlDataAdapter("select MAX(CONVERT(numeric(18,0),RevNo)) as 'Revision' from Tbl_NPDProcessFlowChartHd where EntryNo='" + TxtLocationCode.Text + TxtEntryNo.Text + '/' + TxtAccYear.Text + "'", con);
                SDA.Fill(DS, "Tbl_NPDProcessFlowChartHd");
                int row = DS.Tables[0].Rows.Count;
                for (int i = 0; i < row; i++)
                {
                    if (DS.Tables[0].Rows[i]["Revision"] == DBNull.Value)
                    {
                        count = 1;
                    }
                    else
                    {
                        count = Convert.ToInt32(DS.Tables[0].Rows[i]["Revision"].ToString());
                        count += 1;
                        txtRevisionReason.Clear();
                    }
                }
                TxtDrgRevNo.Text = count.ToString();
                con.Close();
            }
            else
            {
                LblDrgRevNo.Visible = false;
                TxtDrgRevNo.Visible = false;
                LblDate.Visible = false;
                TxtRevDt.Visible = false;
                txtRevisionReason.Visible = false;
                lblRevReason.Visible = false;
                ChkRev.Visible = false;
                TxtPreparedBy.Text = MdlAuto.StrUserName;
                label7.Visible = false;
                label1.Visible = false;
                SqlConnection con;
                con = SW.SwotConnection();
                con.Open();
                DataSet DS = new DataSet();
                SqlDataAdapter SDA = new SqlDataAdapter("select MAX(CONVERT(numeric(18,0),RevNo)) as 'Revision' from Tbl_NPDProcessFlowChartHd where EntryNo='" + TxtEntryNo.Text + "'", con);
                SDA.Fill(DS, "Tbl_NPDProcessFlowChartHd");
                int row = DS.Tables[0].Rows.Count;
                for (int i = 0; i < row; i++)
                {
                    if (DS.Tables[0].Rows[i]["Revision"] != DBNull.Value)
                    {
                        TxtDrgRevNo.Text = DS.Tables[0].Rows[i]["Revision"].ToString();
                    }
                    else
                    {
                        TxtDrgRevNo.Text = "";
                    }
                }
                TxtDrgRevNo.Text = "";
                con.Close();
            }
        }

        private void BtnBrowse_Click(object sender, EventArgs e)
        {
            TabFlowChart.Visible = false;
            groupBox2.Visible = true;
            LblEntry.Visible = true;
            label40.Visible = true;
            LblCust.Visible = true;
            LblCustName.Visible = true;
            LblPart.Visible = true;
            LblName.Visible = true;
            TxtInnEntry.Visible = true;
            TxtInnCustCode.Visible = true;
            TxtInnPartCode.Visible = true;
            TxtInnDate.Visible = true;
            TxtInnCustName.Visible = true;
            TxtInnPartName.Visible = true;
            GrdPFD.Visible = true;
            btnok.Visible = true;
            BtnCancel1.Visible = true;


            if (BtnSubmit.Text == "&Submit")
            {

                TxtInnEntry.Text = TxtEntryNo.Text + '/' + TxtAccYear.Text;
                TxtInnCustCode.Text = TxtCustomerCode.Text;
                TxtInnPartCode.Text = TxtPartNo.Text;
                TxtInnDate.Text = TxtEntryDate.Text;
                TxtInnCustName.Text = TxtCustomerName.Text;
                TxtInnPartName.Text = TxtPartName.Text;
                GrdPFD.Rows.Clear();
                GrdPFD.RowCount = 1;
            }
            else
            {
                DisplayEnquiryFeasibility();
            }


        }


        private void DisplayEnquiryFeasibility()
        {
            GrdPFD.Rows.Clear();
            TxtInnEntry.Text = TxtEntryNo.Text + '/' + TxtAccYear.Text;
            TxtInnDate.Text = Convert.ToDateTime(TxtEntryDate.Text).ToString("dd/MM/yyyy");
            TxtInnCustCode.Text = TxtCustomerCode.Text;
            TxtInnCustName.Text = TxtCustomerName.Text;
            TxtInnPartCode.Text = TxtPartNo.Text;
            TxtInnPartName.Text = TxtPartName.Text;
            DataSet DS = new DataSet();
            DS = BL.SelectProcessNPDFlowChart(TxtLocationCode.Text + TxtEntryNo.Text + '/' + TxtAccYear.Text, "Update");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i <= DS.Tables[0].Rows.Count - 1; i++)
                {
                    GrdPFD.Rows.Add();
                    TxtInnEntry.Text = TxtEntryNo.Text + '/' + TxtAccYear.Text;
                    TxtInnDate.Text = Convert.ToDateTime(TxtEntryDate.Text).ToString("dd/MM/yyyy");
                    TxtInnCustCode.Text = TxtCustomerCode.Text;
                    TxtInnCustName.Text = TxtCustomerName.Text;
                    TxtInnPartCode.Text = TxtPartNo.Text;
                    TxtInnPartName.Text = TxtPartName.Text;
                    GrdPFD.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["DocNo"].ToString();
                    GrdPFD.Rows[i].Cells[1].Value = DS.Tables[0].Rows[i]["DocName"].ToString();
                    GrdPFD.Rows[i].Cells[4].Value = DS.Tables[0].Rows[i]["DrawingPath"].ToString();
                }
            }
            SW.SWRowHeaderNo(GrdPFD);



        
        }

        private void BtnUpload_Click(object sender, EventArgs e)
        {
            //if (TxtDrawing.Text != "")
            //{
            //    string StrFolderPath = "";
            //    String Path = Convert.ToString(TxtDrawing.Text);
            //    string item = Convert.ToString(TxtPartNo.Text);
            //    FileCopy2(Path, item);
            //    TxtDrawing.Text = Convert.ToString(UplodeFile);
            //    MessageBox.Show("File Uploaded Successfully", SW.strCompanyName);
            //    //StrFolderPath = Path.GetDirectoryName(Application.ExecutablePath) + "\\Images\\Channels.jpg";
            //    //pictureBox1.ImageLocation = StrFolderPath;

            //    StrFolderPath = System.IO.Path.GetDirectoryName(Application.ExecutablePath) + "\\Image File|*.jpg||*.gif||*.bmp";
            //    StrFolderPath = TxtDrawing.Text;
            //    pictureBox1.ImageLocation = StrFolderPath;
            //    pictureBox1.SizeMode = PictureBoxSizeMode.StretchImage;

            //}
        }


        private void FileCopy2(string filepath, string Item)
        {
            try
            {

                string sp = filepath;
                string[] sps;

                sps = sp.Split(".".ToCharArray());

                string fileName = TxtEntryNo.Text + TxtPartNo.Text + Convert.ToString(Convert.ToString(Item)) + TxtDrawing.Text ;
                string sourcePath = filepath;
                string targetPath = System.IO.Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().Location) + "\\ProcessFlowDiagram";

                string sourceFile = System.IO.Path.Combine(sourcePath);
                UplodeFile = System.IO.Path.Combine(sourcePath);
                string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                if (!System.IO.Directory.Exists(targetPath))
                {
                    System.IO.Directory.CreateDirectory(targetPath);
                }
                UplodeFile = destFile;
                string ExsitFile = System.IO.Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().Location) + "\\ProcessFlowDiagram\\" + fileName + "." + sps.Last();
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

        private void GrdEditProcessNPDFlowChart_MouseClick_1(object sender, MouseEventArgs e)
        {
            try
            {
                if (GrdEditProcessNPDFlowChart.MouseRow > 0)
                {
                    int CurrentRow = GrdEditProcessNPDFlowChart.Row;
                    if (CurrentRow >= 1)
                    {
                        if (Convert.ToString(GrdEditProcessNPDFlowChart[CurrentRow, 1]) != "" || Convert.ToString(GrdEditProcessNPDFlowChart[CurrentRow, 1]) != null)
                        {
                            if (GrdEditProcessNPDFlowChart.ColSel == 5)
                            {
                                SW.SetFunctionalrights("NPD", "Process Flow Diagram");
                                //  MonthlySchedule_Activated("", e);
                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                string sp = Convert.ToString(GrdEditProcessNPDFlowChart[CurrentRow, 1]);
                                string[] sps;
                                sps = sp.Split("/".ToCharArray());
                                TxtEntryNo.Text = Convert.ToString(GrdEditProcessNPDFlowChart[CurrentRow, 1]).Substring(sps[0].Length - 5, 5);
                                AutoCodeGen();
                                //TxtSchAcc.Text = sps[1];
                                DisplayHeaderTable(sp);
                                DisplayDtTable(sp);
                                DisplayDtTable2(sp);

                                TabFlowChart.SelectedTab = Add;

                                SW.SWFormButtonStatus(this, "Update");

                                GrdProcessNPDFlowChart.Col = 1;
                                TxtPreparedBy.Text = MdlAuto.StrUserName;
                            }
                            else if (GrdEditProcessNPDFlowChart.ColSel == 6)
                            {
                                SW.SetFunctionalrights("NPD", "Process Flow Diagram");
                                StrAction = "Delete";
                                GrdEditProcessNPDFlowChart.Col = 1;
                                string SchNo = Convert.ToString(GrdEditProcessNPDFlowChart[CurrentRow, 1]);
                                //string TblSchNo = SW.SWGet_Name("MonthSchNo", "Tbl_SchMonthHd", "MonthSchNo", SchNo);
                                //if (SchNo == TblSchNo)
                                //{
                                //if (SW.ChkReverseData("This Schedule No", "Tbl_SchAmdHd", "MonthSchNo", Convert.ToString(GrdEditProcessNPDFlowChart[CurrentRow, 1]), "", "", "Schedule Amendment"))
                                //{
                                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        String StrDeleteErrorResult;
                                        DataTable DeleteDtData = new DataTable();
                                        DeleteDtData = BL.DeleteProcessNPDFlowChart(Convert.ToString(GrdEditProcessNPDFlowChart[CurrentRow, 1]), "Delete");

                                        StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                        if (StrDeleteErrorResult == "547")
                                        {
                                            MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                        }
                                        else if (StrDeleteErrorResult == "No Error")
                                        {
                                            MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                            TxtEntryNo.Clear();
                                            FillGrid();
                                            GrdProcessNPDFlowChart.Rows.Count = 1;
                                            SW.SWCntrlsClear(this);
                                            StrAction = "Save";
                                            SW.SWFormButtonStatus(this, "Save");
                                            GrdProcessNPDFlowChart.Rows.Count = 2;
                                            int Row = GrdProcessNPDFlowChart.Row;
                                            TxtPreparedBy.Text = MdlAuto.StrUserName;
                                            //SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
                                            //DTP4.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));


                                        }
                                        else
                                        {
                                            MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                        }
                                    }

                                    //}
                                }
                            }

                        }
                    }
                }

            //}
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmProcessNPDFlowChart_Load(object sender, EventArgs e)
        {
            try
            {
                //SW.SWGridColor(GrdProcessNPDFlowChart);
                SW.SWRowHeaderNoComp(GrdProcessNPDFlowChart);

                //SW.SWGridColor(GrdEditProcessNPDFlowChart);
                SW.SWRowHeaderNoComp(GrdEditProcessNPDFlowChart);


                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                CodeGen();
                FillGrid();
                TxtLocationCode.Focus();
                LblDrgRevNo.Visible = false;
                TxtDrgRevNo.Visible = false;
                LblDate.Visible = false;
                TxtRevDt.Visible = false;
                txtRevisionReason.Visible = false;
                lblRevReason.Visible = false;
                ChkRev.Visible = false;
                TxtPreparedBy.Text = MdlAuto.StrUserName;
                label7.Visible = false;
                label1.Visible = false;
                AutoCodeGen();

                DtData2.Columns.Add(new DataColumn("InnEntryNo", typeof(String)));
                DtData2.Columns.Add(new DataColumn("InnEntryDate", typeof(String)));
                DtData2.Columns.Add(new DataColumn("InnCustomerCode", typeof(String)));
                DtData2.Columns.Add(new DataColumn("InnCustomerName", typeof(String)));
                DtData2.Columns.Add(new DataColumn("InnPartNo", typeof(String)));
                DtData2.Columns.Add(new DataColumn("InnPartName", typeof(String)));
                DtData2.Columns.Add(new DataColumn("DocNo", typeof(String)));
                DtData2.Columns.Add(new DataColumn("DocName", typeof(String)));
                DtData2.Columns.Add(new DataColumn("DrawingPath", typeof(String)));
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                //BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdProcessNPDFlowChart_DoubleClick(object sender, EventArgs e)
        {
            if (GrdProcessNPDFlowChart.ColSel == 1)
            {

                Callsearch("ProcessIdentified");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProcessFlowDiagram");
                FrmV.Show(this);
              
            }
        }

        private void GrdProcessNPDFlowChart_KeyDown_4(object sender, KeyEventArgs e)
        {
            int selectedRow = GrdProcessNPDFlowChart.Row;

            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
            }

            if (GrdProcessNPDFlowChart.ColSel == 1)
            {
                //SWOT_MFG.FeasibilityRevPOP RevPop = new SWOT_MFG.FeasibilityRevPOP(DtData8);
                //RevPop.Show(this);
                Callsearch("ProcessIdentified");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProcessFlowDiagram");
                FrmV.Show(this);
            }
            if (e.KeyCode == Keys.F2)
            {
                if (GrdProcessNPDFlowChart.Rows.Count > 1)
                {
                    SW.C1RowDelete(GrdProcessNPDFlowChart);
                    SW.SWRowHeaderNocomp(GrdProcessNPDFlowChart);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(GrdProcessNPDFlowChart);
                SW.SWRowHeaderNocomp(GrdProcessNPDFlowChart);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(GrdProcessNPDFlowChart, GrdProcessNPDFlowChart.Cols.Count, 13);
                SW.SWRowHeaderNocomp(GrdProcessNPDFlowChart);
            }
        }

        private void btnok_Click(object sender, EventArgs e)
        {
            InnerDataDel(DtData2);

            if (BtnSubmit.Text == "&Submit" || BtnSubmit.Text == "&Update")
                {
                    DisplayEnquiryUpload();
                }
               

            TabFlowChart.Visible = true;
            groupBox2.Visible = false;
        }

        private void DisplayEnquiryUpload()
        {

            for (int i = 0; i < GrdPFD.RowCount - 1; i++)
            {
                DRow2 = DtData2.NewRow();
                //int CurrentRow = GrdCustEnq.RowCount;
                DRow2["InnEntryNo"] = TxtInnEntry.Text;
                DRow2["InnEntryDate"] = TxtInnDate.Text;
                DRow2["InnCustomerCode"] = TxtInnCustCode.Text;
                DRow2["InnCustomerName"] = TxtInnCustName.Text;
                DRow2["InnPartNo"] = TxtInnPartCode.Text;
                DRow2["InnPartName"] = TxtInnPartName.Text;

                DRow2["DocNo"] = Convert.ToString(GrdPFD.Rows[i].Cells[0].Value);
                DRow2["DocName"] = Convert.ToString(GrdPFD.Rows[i].Cells[1].Value);
                if (Convert.ToString(GrdPFD.Rows[i].Cells[4].Value) != "")
                {
                    String Path = Convert.ToString(GrdPFD.Rows[i].Cells[4].Value);
                    string item = Convert.ToString(GrdPFD.Rows[i].Cells[1].Value);
                    FileCopy2(Path, item);
                    //  DRow["DrawingNoPath"] = Convert.ToString(flowgrid.Rows[i].Cells[18].Value);
                    DRow2["DrawingPath"] = Convert.ToString(UplodeFile);
                }
                //DRow7["DocUpload"] = Convert.ToString(GrdCustEnq.Rows[i].Cells[4].Value);

                DtData2.Rows.Add(DRow2);
                DtAllocate2 = DtData2;
            }

            SW.SWRowHeaderNo(GrdPFD);
        }


        private void InnerDataDel(DataTable DT1)
        {
            try
            {
                //int CurrentRow = GrdItemsReq.RowSel;
                string VntGrnNo;
                VntGrnNo = TxtPartNo.Text;
                //string CategoryCode =
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        //string CategoryCode = Convert.ToString(GrdCustEnq.CurrentRow.Cells[2].Value);
                        string ItemCode = TxtInnPartCode.Text;

                        if ((DtData2.Rows[j - 1]["InnPartNo"].ToString() == TxtPartNo.Text))
                        {
                            DtData2.Rows.Remove(DtData2.Rows[j - 1]);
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

        private void GrdPFD_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdPFD.CurrentCell.ColumnIndex == 2)
            {

                if (Convert.ToString(GrdPFD.CurrentRow.Cells[0].Value) != "")
                {
                    DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
                    if (result == DialogResult.OK) // Test result.
                    {
                        string file = openFileDialog1.FileName;
                        String filename = DialogResult.ToString();
                        GrdPFD.CurrentRow.Cells[4].Value = file;
                        FileExtension = Path.GetExtension(Convert.ToString(GrdPFD.CurrentRow.Cells[4].Value));


                    }
                }
            }


            else if (GrdPFD.CurrentCell.ColumnIndex == 3)
            {

                if (Convert.ToString(GrdPFD.CurrentRow.Cells[0].Value) != "")
                {
                    //if (BtnSubmit.Text == "&Update")
                    //{
                    if (Convert.ToString(GrdPFD.CurrentRow.Cells[4].Value) != "")
                    {
                        System.Diagnostics.Process.Start(Convert.ToString(GrdPFD.CurrentRow.Cells[4].Value));
                    }
                    //   }
                }

            }
        }

        private void GrdPFD_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdPFD, 0, 13);
                }
                if (e.KeyCode == Keys.F2)
                {

                    SW.STRowDelete(GrdPFD);
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdPFD.Rows.Insert(GrdPFD.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdPFD);
                SW.CopyAndPaste(GrdPFD, e);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnCancel1_Click(object sender, EventArgs e)
        {
            TabFlowChart.Visible = true;
            groupBox2.Visible = false;
            TxtInnCustCode.Clear();
            TxtInnCustName.Clear();
            TxtInnDate.Clear();
            TxtInnEntry.Clear();
            TxtInnPartCode.Clear();
            TxtInnPartName.Clear();
            GrdPFD.Rows.Clear();
             GrdPFD.RowCount = 1;
        }
       
    }
}
