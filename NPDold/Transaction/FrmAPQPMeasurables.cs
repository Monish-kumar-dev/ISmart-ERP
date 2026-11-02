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
    public partial class FrmAPQPMeasurables : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();        
        String StrAction, ErrorResult;
        DataTable DtData = new DataTable();
        int _intIncNo;
        DataTable dt = new DataTable();       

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

        public FrmAPQPMeasurables()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            TxtPreparedBy.Text = MdlAuto.StrUserName;
        }

        private void FrmAPQPMeasurable_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("TS", "APQP Measurable");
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

        private void FrmAPQPMeasurable_Load(object sender, EventArgs e)
        {
            try
            {
              

                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                CodeGen();
                FillGrid();
                TxtLocationCode.Focus();
                GrdDetails();
                TxtFromDt.Text = ("01/04/" + MdlAuto.StrAccYear.Substring(0, 4));
                TxtToDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                TxtPreparedBy.Text = MdlAuto.StrUserName;
                SW.SWRowHeaderNocomp(FlexGrdAAPQP);
                SW.SWRowHeaderNocomp(FGrdEAPQP);
                SW.SWRowHeaderNocomp(FlxGrdQuality);
                SW.SWRowHeaderNocomp(FlxGrdProcess);
                SW.SWRowHeaderNocomp(FlxGrdCost);
                
               // TxtEntryNo.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                //BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void GrdDetails()
        {
            //FlexGrdRiskana.Rows.Count = 1;
            //for (int i = 0; i < FlexGrdRiskana.Rows.Count - 1 ; i++)
            //{
            //FlexGrdAAPQP.Rows.Add(27);
            //(FlexGrdAAPQP[1, 1]) = "Productivity";
            //(FlexGrdAAPQP[2, 1]) = "Sheet Shearing";
            //(FlexGrdAAPQP[3, 1]) = "Blanking";
            //(FlexGrdAAPQP[4, 1]) = "Numbering";
            //(FlexGrdAAPQP[5, 1]) = "Forming 1";
            //(FlexGrdAAPQP[6, 1]) = "Forming 2";
            //(FlexGrdAAPQP[7, 1]) = "Holes Pricing ";
            //(FlexGrdAAPQP[8, 1]) = "Dispatch";
            //(FlexGrdAAPQP[9, 1]) = "";
            //(FlexGrdAAPQP[10, 1]) = "Quality";
            //(FlexGrdAAPQP[11, 1]) = "Internal Rejection ";
            //(FlexGrdAAPQP[12, 1]) = "Inward Rejection ";
            //(FlexGrdAAPQP[13, 1]) = "Customer end rejection";
            //(FlexGrdAAPQP[14, 1]) = "Customer complaints";
            //(FlexGrdAAPQP[15, 1]) = "Process capabilty";
            //(FlexGrdAAPQP[16, 1]) = "";
            //(FlexGrdAAPQP[17, 1]) = "";
            //(FlexGrdAAPQP[18, 1]) = "";
            //(FlexGrdAAPQP[19, 1]) = "";
            //(FlexGrdAAPQP[20, 1]) = "";
            //(FlexGrdAAPQP[21, 1]) = "";
            //(FlexGrdAAPQP[22, 1]) = "Cost";
            //(FlexGrdAAPQP[23, 1]) = "Sheet Shearing";
            //(FlexGrdAAPQP[24, 1]) = "Blanking";
            //(FlexGrdAAPQP[25, 1]) = "Numbering";
            //(FlexGrdAAPQP[26, 1]) = "Forming 1";
            //(FlexGrdAAPQP[27, 1]) = "Forming 2";

            //SW.SWRowHeaderNocomp(FlexGrdAAPQP);
          
        }
        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                //if (TxtLocationCode.Text != "")
                //{
                _intIncNo = SW.SWGetMaxCode("Tbl_APQPMeasurablesHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                    TxtEntryNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                    TxtEntryDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    txtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                //}
            }
            TxtLocationCode.Focus();
          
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
                    DtData.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    CodeGen();
                    StrAction = "Save";
                    TxtLocationCode.Focus();
                    //TxtEntryNo.Focus();
                    FillGrid();
                    FlexGrdAAPQP.Rows.Count = 1;
                    FlexGrdAAPQP.Rows.Count = 2;
                    FlxGrdQuality.Rows.Count = 1;
                    FlxGrdQuality.Rows.Count = 2;
                    FlxGrdProcess.Rows.Count = 1;
                    FlxGrdProcess.Rows.Count = 2;
                    FlxGrdCost.Rows.Count = 1;
                    FlxGrdCost.Rows.Count = 2;
                    TxtPreparedBy.Text = MdlAuto.StrUserName;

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
                if (TxtLocationCode.Text == "")
                {
                    MessageBox.Show("Location should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtLocationCode.Focus();
                }
               
                else
                {
                    if (SW.ValidateForm(this))
                    {
                        if (SW.SWFlxGridValidate(FlexGrdAAPQP))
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

        private void FrmAPQPMeasurable_KeyPress(object sender, KeyPressEventArgs e)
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
            if (StrAction == "Save")
            {
                CodeGen();
            }
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
          
            DataTable DtData1 = new DataTable();
            DataTable DtAllocate1 = new DataTable();
           
            DataTable DtData2 = new DataTable();
            DataTable DtAllocate2 = new DataTable();
           
            DataTable DtData3 = new DataTable();
            DataTable DtAllocate3 = new DataTable();

            string com = TxtLocationCode.Text + TxtEntryNo.Text + "/" + txtAccYear.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("Parameter", typeof(string)));
            DtData.Columns.Add(new DataColumn("UOM", typeof(string)));
            DtData.Columns.Add(new DataColumn("Planned", typeof(string)));
            DtData.Columns.Add(new DataColumn("Actual", typeof(string)));
            DtData.Columns.Add(new DataColumn("CorrectiveAction", typeof(string)));
            DtData.Columns.Add(new DataColumn("Resp", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));

            for (int i = 0; i < FlexGrdAAPQP.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["EntryNo"] = Convert.ToString(com);
                DRow["Parameter"] = Convert.ToString(FlexGrdAAPQP[i + 1, 1]);
                DRow["UOM"] = Convert.ToString(FlexGrdAAPQP[i + 1, 2]);
                DRow["Planned"] = Convert.ToString(FlexGrdAAPQP[i + 1, 3]);
                DRow["Actual"] = Convert.ToString(FlexGrdAAPQP[i + 1, 4]);
                DRow["CorrectiveAction"] = Convert.ToString(FlexGrdAAPQP[i + 1, 5]);
                DRow["Resp"] = Convert.ToString(FlexGrdAAPQP[i + 1, 8]);
                DRow["SINO"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            DataRow DRow1 = null;
            DtData1.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Parameter", typeof(string)));
            DtData1.Columns.Add(new DataColumn("UOM", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Planned", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Actual", typeof(string)));
            DtData1.Columns.Add(new DataColumn("CorrectiveAction", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Resp", typeof(string)));
            DtData1.Columns.Add(new DataColumn("SINO", typeof(int)));

            for (int i = 0; i < FlxGrdQuality.Rows.Count - 1; i++)
            {
                DRow1 = DtData1.NewRow();
                DRow1["EntryNo"] = Convert.ToString(com);
                DRow1["Parameter"] = Convert.ToString(FlxGrdQuality[i + 1, 1]);
                DRow1["UOM"] = Convert.ToString(FlxGrdQuality[i + 1, 2]);
                DRow1["Planned"] = Convert.ToString(FlxGrdQuality[i + 1, 3]);
                DRow1["Actual"] = Convert.ToString(FlxGrdQuality[i + 1, 4]);
                DRow1["CorrectiveAction"] = Convert.ToString(FlxGrdQuality[i + 1, 5]);
                DRow1["Resp"] = Convert.ToString(FlxGrdQuality[i + 1, 8]);
                DRow1["SINO"] = Convert.ToInt32(i + 1);
                DtData1.Rows.Add(DRow1);
                DtAllocate1 = DtData1;
            }


            DataRow DRow2 = null;
            DtData2.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData2.Columns.Add(new DataColumn("Parameter", typeof(string)));
            DtData2.Columns.Add(new DataColumn("UOM", typeof(string)));
            DtData2.Columns.Add(new DataColumn("Planned", typeof(string)));
            DtData2.Columns.Add(new DataColumn("Actual", typeof(string)));
            DtData2.Columns.Add(new DataColumn("CorrectiveAction", typeof(string)));
            DtData2.Columns.Add(new DataColumn("Resp", typeof(string)));
            DtData2.Columns.Add(new DataColumn("SINO", typeof(int)));

            for (int i = 0; i < FlxGrdProcess.Rows.Count - 1; i++)
            {
                DRow2 = DtData2.NewRow();
                DRow2["EntryNo"] = Convert.ToString(com);
                DRow2["Parameter"] = Convert.ToString(FlxGrdProcess[i + 1, 1]);
                DRow2["UOM"] = Convert.ToString(FlxGrdProcess[i + 1, 2]);
                DRow2["Planned"] = Convert.ToString(FlxGrdProcess[i + 1, 3]);
                DRow2["Actual"] = Convert.ToString(FlxGrdProcess[i + 1, 4]);
                DRow2["CorrectiveAction"] = Convert.ToString(FlxGrdProcess[i + 1, 5]);
                DRow2["Resp"] = Convert.ToString(FlxGrdProcess[i + 1, 8]);
                DRow2["SINO"] = Convert.ToInt32(i + 1);
                DtData2.Rows.Add(DRow2);
                DtAllocate2 = DtData2;
            }

            DataRow DRow3 = null;
            DtData3.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData3.Columns.Add(new DataColumn("Parameter", typeof(string)));
            DtData3.Columns.Add(new DataColumn("UOM", typeof(string)));
            DtData3.Columns.Add(new DataColumn("Planned", typeof(string)));
            DtData3.Columns.Add(new DataColumn("Actual", typeof(string)));
            DtData3.Columns.Add(new DataColumn("CorrectiveAction", typeof(string)));
            DtData3.Columns.Add(new DataColumn("Resp", typeof(string)));
            DtData3.Columns.Add(new DataColumn("SINO", typeof(int)));

            for (int i = 0; i < FlxGrdCost.Rows.Count - 1; i++)
            {
                DRow3 = DtData3.NewRow();
                DRow3["EntryNo"] = Convert.ToString(com);
                DRow3["Parameter"] = Convert.ToString(FlxGrdCost[i + 1, 1]);
                DRow3["UOM"] = Convert.ToString(FlxGrdCost[i + 1, 2]);
                DRow3["Planned"] = Convert.ToString(FlxGrdCost[i + 1, 3]);
                DRow3["Actual"] = Convert.ToString(FlxGrdCost[i + 1, 4]);
                DRow3["CorrectiveAction"] = Convert.ToString(FlxGrdCost[i + 1, 5]);
                DRow3["Resp"] = Convert.ToString(FlxGrdCost[i + 1, 8]);
                DRow3["SINO"] = Convert.ToInt32(i + 1);
                DtData3.Rows.Add(DRow3);
                DtAllocate3 = DtData3;
            }
            DtInsert = BL.APQPMeasu(TxtLocationCode.Text + TxtEntryNo.Text + "/" + txtAccYear.Text, TxtEntryDate.Text, txtAccYear.Text, TxtEntryNo.Text, TxtCustcode.Text, TxtCustName.Text, TxtPartNo.Text, TxtPartName.Text, TxtLocationCode.Text,
                       TxtRevNo.Text,SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), FlagType, 
                       DtAllocate,DtAllocate1,DtAllocate2,DtAllocate3,TxtPreparedBy.Text,TxtApprovedBy.Text);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                FlexGrdAAPQP.Rows.Count = 1;
                FlexGrdAAPQP.Rows.Count = 2;
                FlxGrdQuality.Rows.Count = 1;
                FlxGrdQuality.Rows.Count = 2;
                FlxGrdProcess.Rows.Count = 1;
                FlxGrdProcess.Rows.Count = 2;
                FlxGrdCost.Rows.Count = 1;
                FlxGrdCost.Rows.Count = 2;
             
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtEntryNo.Focus();

                FillGrid();
                CodeGen();
                TxtPreparedBy.Text = MdlAuto.StrUserName;

                SW.SWRowHeaderNocomp(FlexGrdAAPQP);
                SW.SWRowHeaderNocomp(FGrdEAPQP);
                SW.SWRowHeaderNocomp(FlxGrdQuality);
                SW.SWRowHeaderNocomp(FlxGrdProcess);
                SW.SWRowHeaderNocomp(FlxGrdCost);
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }


        private void FillGrid()
        {

            DataSet Filldt = new DataSet();
            FGrdEAPQP.Rows.Count = 1;

            Filldt = BL.SelectAPQPMeasurable("", "EditFill");

            int row = Filldt.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    FGrdEAPQP.Rows.Add();
                    //FGrdEAPQP[i + 1, 1] = Filldt.Tables[0].Rows[i]["LocationCode"].ToString();
                    FGrdEAPQP[i + 1, 2] = Filldt.Tables[0].Rows[i]["EntryNo"].ToString();
                    FGrdEAPQP[i + 1, 3] = Convert.ToDateTime(Filldt.Tables[0].Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                    FGrdEAPQP[i + 1, 4] = Filldt.Tables[0].Rows[i]["PartNo"].ToString();
                    FGrdEAPQP[i + 1, 5] = Filldt.Tables[0].Rows[i]["PartName"].ToString();
                    FGrdEAPQP[i + 1, 6] = Filldt.Tables[0].Rows[i]["CustomerCode"].ToString();
                    FGrdEAPQP[i + 1, 7] = Filldt.Tables[0].Rows[i]["CustomerName"].ToString();
                }
                SW.SWRowHeaderNocomp(FGrdEAPQP);
            }
            //if (Filldt.Rows.Count > 0)
            //{
            //    for (int i = 0; i < Filldt.Rows.Count; i++)
            //    {
            //        FGrdEAPQP.Rows.Add();
            //        FGrdEAPQP[i + 1, 0] = Filldt.Rows[i]["RowNumber"].ToString();
            //        FGrdEAPQP[i + 1, 1] = Filldt.Rows[i]["LocationCode"].ToString();
            //        FGrdEAPQP[i + 1, 1] = Filldt.Rows[i]["EntryNo"].ToString();
            //        FGrdEAPQP[i + 1, 2] = Convert.ToDateTime(Filldt.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
            //        FGrdEAPQP[i + 1, 3] = Filldt.Rows[i]["PartNo"].ToString();
            //        FGrdEAPQP[i + 1, 4] = SW.SWGet_Name("PartName", "Tbl_Tbl_NPDAPQPHd", "EntryNo", Filldt.Rows[i]["EntryNo"].ToString());
            //        FGrdEAPQP[i + 1, 5] = Filldt.Rows[i]["CustomerCode"].ToString();
            //        FGrdEAPQP[i + 1, 6] = SW.SWGet_Name("Customer", "Tbl_Tbl_NPDAPQPHd", "CustomerCode", Filldt.Rows[i]["CustomerCode"].ToString());
            //        //FlexGrdEAPQP[i + 1, 7] = Filldt.Rows[i]["LocationCode"].ToString();
            //        //FlexGrdEAPQP[i + 1, 8] = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", Filldt.Rows[i]["LocationCode"].ToString());

            //    }
            //}
        }

 
        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "APQPMeas":
                        SW.SWComSearch("select distinct EntryNo,EntryDate from Tbl_APQPMeasurablesHd ", "APQPMeas", "EntryNo", "EntryDate", this, "", "Entry No", "Entry Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    //case "Customer":
                    //   SW.SWComSearch("select distinct CustomerCode,CustomerName from Tbl_Customer", "Customer", "CustomerCode", "CustomerName", this, "", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //    break;

                    //case "Part":
                    //    SW.SWComSearch("select distinct PartNo,PartName from Tbl_PartMaster where PartType='Part'", "Part", "PartNo", "PartName", this, "where", "Part No", "Part Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //    break;
                    case "Part":
                        SW.SWComSearch("Select distinct b.ItemCode,a.ItemName,b.CustomerCode,c.CustomerName from Tbl_ItemHd a,Tbl_NpdPartMaster b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and b.CustomerCode=c.CustomerCode and b.ItemCode not in (select distinct d.PartNo from Tbl_APQPMeasurablesHd d where b.ItemCode=d.PartNo)", "Part", "b.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerCode", "Customer Code", "c.CustomerName", "Customer Name", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Location":
                        SW.SWComSearch(" Select distinct LocationCode,LocationName from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "PartEdit":
                        SW.SWComSearch("select Distinct PartNo,PartName  From Tbl_APQPMeasurablesHd where EntryNo='" + TxtEntry.Text + "' ", "PartEdit", "PartNo", "PartName", this, "", "Part No", "Part Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        //SW.SWComSearch("select Distinct PartNo,PartName  From Tbl_NPDAPQPHd Union all select Distinct ItemCode,ItemName  From Tbl_ItemHd where Category ='Finished Goods'", "Part", "PartNo", "PartName", this, "", "Part No", "Part Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "ApprovedBy":
                        SW.SWComSearch("select distinct EmployeeCode,EmployeeName from Tbl_EmployeeMaster ", "ApprovedBy", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "APQP":
                        SW.SWComSearch("SELECT distinct ProcessesIdentified FROM Tbl_EquipReqDt a,Tbl_Feasibility b WHERE a.EntryNo=b.EntryNo and b.PartNo='" + TxtPartNo.Text + "'", "APQP", "ProcessesIdentified", "", this, "WHERE", "Processes Identified", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                int selectedRow = FlexGrdAAPQP.Row;
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                        
                    case "APQPMeas":
                        TxtSEntryNo.Text = FrmView.listvar;
                        break;
                  
                    case "Part":
                        TxtPartNo.Text = FrmView.listvar;
                        TxtPartName.Text = FrmView.ListSubVar;
                        TxtCustcode.Text = FrmView.ListSubVar1;
                        TxtCustName.Text = FrmView.ListSubVar2;
                        break;
                  
                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        break;

                    case "ApprovedBy":
                        TxtApprovedBy.Text = FrmView.ListSubVar;
                        break;

                    case "APQP" :
                        int RowCount = FlexGrdAAPQP.RowSel;
                        if (SW.SWFlexGridCheckReapted(FlexGrdAAPQP, FrmView.listvar, 1))
                        {
                            RowCount = FlexGrdAAPQP.Rows.Count;
                            FlexGrdAAPQP[RowCount - 1, 1] = FrmView.listvar;
                        }
                        else
                        {
                            MessageBox.Show("This Processes Identified Already Exists", SW.strCompanyName);
                        }
                        //FlexGrdAAPQP[selectedRow, 1] = FrmView.listvar;
                    break;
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
            DS = BL.SelectAPQPMeasurable(EntryNo, "SelectHd");
            if (DS.Tables[0].Rows.Count > 0)
            {
                if (Convert.ToString(DS.Tables[0].Rows[0]["EntryDate"]) == "")
                {
                    TxtEntryDate.Text = "";
                }
                else
                {
                    TxtEntryDate.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["EntryDate"]).ToString("dd/MM/yyyy");
                }
                TxtCustcode.Text = DS.Tables[0].Rows[0]["CustomerCode"].ToString();
                TxtCustName.Text = DS.Tables[0].Rows[0]["CustomerName"].ToString();
                TxtPartNo.Text = DS.Tables[0].Rows[0]["PartNo"].ToString();
                TxtPartName.Text =DS.Tables[0].Rows[0]["PartName"].ToString();  
                TxtLocationCode.Text = DS.Tables[0].Rows[0]["LocationCode"].ToString();
                TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                TxtPreparedBy.Text =DS.Tables[0].Rows[0]["PreparedBy"].ToString();
                TxtApprovedBy.Text = DS.Tables[0].Rows[0]["ApprovedBy"].ToString(); 
            }
        }

        public void DisplayDtTable(String EntryNo)
        {
            FlexGrdAAPQP.Rows.Count = 1;

            DataSet DS = new DataSet();
            DS = BL.SelectAPQPMeasurable(EntryNo, "SelectDt");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                
                for (int i = 0; i < row; i++)
                {
                    FlexGrdAAPQP.Rows.Add();

           
                    FlexGrdAAPQP[i + 1, 1] = DS.Tables[0].Rows[i]["Parameter"].ToString();
                    FlexGrdAAPQP[i + 1, 2] = DS.Tables[0].Rows[i]["UOM"].ToString();
                    FlexGrdAAPQP[i + 1, 3] = DS.Tables[0].Rows[i]["Planned"].ToString();
                    FlexGrdAAPQP[i + 1, 4] = DS.Tables[0].Rows[i]["Actual"].ToString();
                    FlexGrdAAPQP[i + 1, 5] = DS.Tables[0].Rows[i]["CorrectiveAction"].ToString();
                    FlexGrdAAPQP[i + 1, 8] = DS.Tables[0].Rows[i]["Resp"].ToString();
                   
                }
                SW.SWRowHeaderNocomp(FlexGrdAAPQP);
                
            }
        }

        public void DisplayDtTable1(String EntryNo)
        {
            FlxGrdQuality.Rows.Count = 1;

            DataSet DS = new DataSet();
            DS = BL.SelectAPQPMeasurable(EntryNo, "Quality");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
             for (int i = 0; i < row; i++)
                {
                    FlxGrdQuality.Rows.Add();
                    FlxGrdQuality[i + 1, 1] = DS.Tables[0].Rows[i]["Parameter"].ToString();
                    FlxGrdQuality[i + 1, 2] = DS.Tables[0].Rows[i]["UOM"].ToString();
                    FlxGrdQuality[i + 1, 3] = DS.Tables[0].Rows[i]["Planned"].ToString();
                    FlxGrdQuality[i + 1, 4] = DS.Tables[0].Rows[i]["Actual"].ToString();
                    FlxGrdQuality[i + 1, 5] = DS.Tables[0].Rows[i]["CorrectiveAction"].ToString();
                    FlxGrdQuality[i + 1, 8] = DS.Tables[0].Rows[i]["Resp"].ToString();

                }
                SW.SWRowHeaderNocomp(FlxGrdQuality);

            }
        }

        public void DisplayDtTable2(String EntryNo)
        {
            FlxGrdProcess.Rows.Count = 1;

            DataSet DS = new DataSet();
            DS = BL.SelectAPQPMeasurable(EntryNo, "ProcessCapability");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    FlxGrdProcess.Rows.Add();
                    FlxGrdProcess[i + 1, 1] = DS.Tables[0].Rows[i]["Parameter"].ToString();
                    FlxGrdProcess[i + 1, 2] = DS.Tables[0].Rows[i]["UOM"].ToString();
                    FlxGrdProcess[i + 1, 3] = DS.Tables[0].Rows[i]["Planned"].ToString();
                    FlxGrdProcess[i + 1, 4] = DS.Tables[0].Rows[i]["Actual"].ToString();
                    FlxGrdProcess[i + 1, 5] = DS.Tables[0].Rows[i]["CorrectiveAction"].ToString();
                    FlxGrdProcess[i + 1, 8] = DS.Tables[0].Rows[i]["Resp"].ToString();

                }
                SW.SWRowHeaderNocomp(FlxGrdProcess);

            }
        }

        public void DisplayDtTable3(String EntryNo)
        {
            FlxGrdCost.Rows.Count = 1;

            DataSet DS = new DataSet();
            DS = BL.SelectAPQPMeasurable(EntryNo, "Cost");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    FlxGrdCost.Rows.Add();
                    FlxGrdCost[i + 1, 1] = DS.Tables[0].Rows[i]["Parameter"].ToString();
                    FlxGrdCost[i + 1, 2] = DS.Tables[0].Rows[i]["UOM"].ToString();
                    FlxGrdCost[i + 1, 3] = DS.Tables[0].Rows[i]["Planned"].ToString();
                    FlxGrdCost[i + 1, 4] = DS.Tables[0].Rows[i]["Actual"].ToString();
                    FlxGrdCost[i + 1, 5] = DS.Tables[0].Rows[i]["CorrectiveAction"].ToString();
                    FlxGrdCost[i + 1, 8] = DS.Tables[0].Rows[i]["Resp"].ToString();

                }
                SW.SWRowHeaderNocomp(FlxGrdCost);

            }
        }
        private void FrmAPQPMeasurable_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
              //  Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsTIS", "Parent", "APQP Measurable Report", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
               // Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsTIS", "Parent", "APQP Measurable Report", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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

        private void TxtSEntryNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("APQPMeas");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQPMeasurableScreen");
                    FrmV.ShowDialog(this);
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
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("APQPMeas");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQPMeasurableScreen");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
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
                label19.Visible = false;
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
                label19.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TblCtrlAPQPMeasurable_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TblCtrlAPQPMeasurable.SelectedTab.Text == "Edit")
                {
                    FlexGrdAAPQP.Rows.Count = 1;
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    TxtFromDt.Text = ("01/04/" + MdlAuto.StrAccYear.Substring(0, 4));
                    TxtToDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    FillGrid();                 
                    CodeGen();
                    TxtPreparedBy.Text = MdlAuto.StrUserName;
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        FlexGrdAAPQP.Rows.Count = 1;
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        TxtPreparedBy.Text = MdlAuto.StrUserName;
                        CodeGen();
                    }
                }
                SW.SWRowHeaderNocomp(FlexGrdAAPQP);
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
                Callsearch("APQPMeas");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQPMeasurableScreen");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

       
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
        }

 
        private void TxtCustcode_DoubleClick(object sender, EventArgs e)
       {
           //try
           //{
           //    //if (TxtLocationCode.Text != "" )
           //    //{
           //        if (BtnSubmit.Text == "&Submit")
           //        {
           //            Callsearch("Customer");
           //            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQPMeasurableScreen");
           //            FrmV.Show(this);
           //        }
           //  //  }
           //    //else
           //    //{
           //    //    MessageBox.Show("location Should not be Empty");
           //    //}

           //}
           //catch (Exception ex)
           //{
           //    MessageBox.Show(ex.Message.ToString());
           //}
        }
        

        private void TxtCustcode_Enter(object sender, EventArgs e)
        {
            //try
            //{
               
            //        lblhelp.Visible = true;
                
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }


        private void TxtCustcode_Leave(object sender, EventArgs e)
        {
            //try
            //{
                

            //   lblhelp.Visible = false;
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtCustcode_KeyDown(object sender, KeyEventArgs e)
        {

            //try
            //{
            //    //if (TxtLocationCode.Text !="")
            //    //{
            //        if (BtnSubmit.Text == "&Submit")
            //        {
            //            int keyCode = (int)Keys.F1;
            //            if ((int)e.KeyCode == keyCode)
            //            {
            //                Callsearch("Customer");
            //                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQPMeasurableScreen");
            //                FrmV.Show(this);
            //            }
            //        }
            //        else
            //        {
            //            e.SuppressKeyPress = false;
            //            e.Handled = true;
            //        }
            //   // }
            //    //else
            //    //{
            //    //    MessageBox.Show("Location Should not be Empty");
            //    //}
            //    e.Handled = true;
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
            
        }

        private void TxtCustcode_KeyPress(object sender, KeyPressEventArgs e)
        {

            //try
            //{
            //    if (BtnSubmit.Text == "&Submit")
            //    {
            //        Callsearch("Customer");
            //        if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            //        {
            //            Callsearch("Customer");
            //            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQPMeasurableScreen");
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

        private void TxtPartNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                //if (TxtLocationCode.Text != "")
                //{
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Part");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQPMeasurableScreen");
                        FrmV.Show(this);
                    }
             //   }
                //else
                //{
                //    MessageBox.Show("Location Should not be Empty");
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
                    lblhelp1.Visible = true;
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
                lblhelp1.Visible = false;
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
                //if (TxtLocationCode.Text != "")
                //{
                //    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Part");
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Part");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQPMeasurableScreen");
                            FrmV.ShowDialog(this);
                        }
               //     }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                // else
                //{
                //    MessageBox.Show("Location Should not be Empty");
                //}
                e.Handled = true;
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
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Part");
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Part");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQPMeasurableScreen");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
                }
           else
              {
                e.Handled = true;
               }
                e.Handled =true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

     
        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
           
        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
           
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            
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

      
        private void FlexGrdAAPQP_Click(object sender, EventArgs e)
        {
            int selectrow = FlexGrdAAPQP.Row;
            if (FlexGrdAAPQP.ColSel == 2)
            {
                FlexGrdAAPQP.Cols[6].Editor = this.CmpUom;
            }
        }

        private void TxtRevNo_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void TxtFromDt_Enter(object sender, EventArgs e)
        {
            try
            {
                //LblSDate.Visible = false;
                if (TxtFromDt.Text != "")
                {
                    if (TxtFromDt.Text.Length < 10)
                    {
                        SW.IsDate(TxtFromDt.Text);
                        TxtFromDt.Clear();
                        TxtFromDt.Focus();
                    }
                    else
                    {
                        if (TxtToDt.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtToDt.Text), Convert.ToDateTime(TxtFromDt.Text), "To Date") == false)
                            {
                                TxtFromDt.Text = "";
                                TxtFromDt.Focus();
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

        private void TxtFromDt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtFromDt);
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

        private void TxtFromDt_Leave(object sender, EventArgs e)
        {
            try
            {
                //LblSDate.Visible = false;
                if (TxtFromDt.Text != "")
                {
                    if (TxtFromDt.Text.Length < 10)
                    {
                        SW.IsDate(TxtFromDt.Text);
                        TxtFromDt.Clear();
                        TxtFromDt.Focus();
                    }
                    else
                    {
                        if (TxtToDt.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtToDt.Text), Convert.ToDateTime(TxtFromDt.Text), "To Date") == false)
                            {
                                TxtFromDt.Text = "";
                                TxtFromDt.Focus();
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

        private void FGrdEAPQP_Click(object sender, EventArgs e)
        {
            try
            {
                  
                int selectedRow =  FGrdEAPQP.Row;
                if (Convert.ToString( FGrdEAPQP[selectedRow, 1]) != "" || Convert.ToString( FGrdEAPQP[selectedRow, 1]) != null)
                {
                    if ( FGrdEAPQP.ColSel == 8)
                    {
                        //FrmAPQPMeasurable_Activated("", e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        string sp = Convert.ToString(FGrdEAPQP[selectedRow, 2]);
                        string[] sps;
                        sps = sp.Split("/".ToCharArray());

                        TxtEntryNo.Text = sps[0].Substring(sps[0].Length - 5, 5);
                        txtAccYear.Text = sps[1];
                        DisplayHeaderTable(Convert.ToString(FGrdEAPQP[selectedRow, 2]));
                        DisplayDtTable(Convert.ToString(FGrdEAPQP[selectedRow, 2]));
                        DisplayDtTable1(Convert.ToString(FGrdEAPQP[selectedRow, 2]));
                        DisplayDtTable2(Convert.ToString(FGrdEAPQP[selectedRow, 2]));
                        DisplayDtTable3(Convert.ToString(FGrdEAPQP[selectedRow, 2]));
                        TblCtrlAPQPMeasurable.SelectedTab = Add;
                        FGrdEAPQP.Col = 1;
                        TxtEntryDate.Enabled = false;

                        SW.SWFormButtonStatus(this, "Update");
                        TxtPreparedBy.Text = MdlAuto.StrUserName;
                    }
                    else if (FGrdEAPQP.ColSel == 9)
                    {
                        //FrmAPQPMeasurable_Activated("", e);
                        //if (MdlAuto.StrDelete == "0")
                        //{
                        //    MessageBox.Show("Delete not allow", CompanyName);
                        //    return;
                        //}

                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.DeleteAPQPMeasurable(Convert.ToString(FGrdEAPQP[selectedRow, 2]), "Delete");
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                TxtSEntryNo.Clear();
                                FillGrid();
                                TxtPreparedBy.Text = MdlAuto.StrUserName;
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_DoubleClick_1(object sender, EventArgs e)
        {
            try
            {
                TxtLocationCode.ReadOnly = true;
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQPMeasurableScreen");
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
                TxtLocationCode.ReadOnly = true;
                if (BtnSubmit.Text == "&Submit")
                {
                    lblhelp2.Visible = true;
                }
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
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    TxtLocationCode.ReadOnly = true;
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQPMeasurableScreen");
                        FrmV.Show(this);
                    }
                }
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
                TxtLocationCode.ReadOnly = true;
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQPMeasurableScreen");
                    FrmV.Show(this);
                    e.Handled = true;
                }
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
                if (BtnSubmit.Text == "&Submit")
                {
                    TxtLocationCode.ReadOnly = true;
                    lblhelp2.Visible = false;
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
                if (BtnSubmit.Text == "&Submit")
                {
                    if (TxtSEntryNo.Text != "")
                    {
                        DataSet DS = new DataSet();
                        DS = BL.SelectAPQPMeasurable(FrmView.listvar, "SelectHd");
                        int row = DS.Tables[0].Rows.Count;
                        FGrdEAPQP.Rows.Count = 1;
                        if (row > 0)
                        {
                            for (int i = 0; i < row; i++)
                            {
                                FGrdEAPQP.Rows.Add();
                                FGrdEAPQP[i + 1, 2] = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                                FGrdEAPQP[i + 1, 3] = DS.Tables[0].Rows[i]["EntryDate"].ToString();
                                FGrdEAPQP[i + 1, 4] = DS.Tables[0].Rows[i]["PartNo"].ToString();
                                FGrdEAPQP[i + 1, 5] = DS.Tables[0].Rows[i]["PartName"].ToString();
                                FGrdEAPQP[i + 1, 6] = DS.Tables[0].Rows[i]["CustomerCode"].ToString();
                                FGrdEAPQP[i + 1, 7] = DS.Tables[0].Rows[i]["CustomerName"].ToString();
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

        private void TxtApprovedBy_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("ApprovedBy");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQPMeasurableScreen");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQPMeasurableScreen");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void FlexGrdAAPQP_KeyDown(object sender, KeyEventArgs e)
        {
            int selectedRow = FlexGrdAAPQP.Row;
            if (e.KeyCode == Keys.F2)
            {
                if (FlexGrdAAPQP.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlexGrdAAPQP);
                    SW.SWRowHeaderNocomp(FlexGrdAAPQP);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(FlexGrdAAPQP);
                SW.SWRowHeaderNocomp(FlexGrdAAPQP);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlexGrdAAPQP, FlexGrdAAPQP.Cols.Count, 13);
                SW.SWRowHeaderNocomp(FlexGrdAAPQP);
            }
            if (e.KeyCode == Keys.F1)
            {
                if (FlexGrdAAPQP.ColSel == 1)
                {
                    Callsearch("APQP");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQPMeasurableScreen");
                    FrmV.Show(this);
                }

            }

        }

        private void FlxGrdQuality_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (FlxGrdQuality.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlxGrdQuality);
                    SW.SWRowHeaderNocomp(FlxGrdQuality);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(FlxGrdQuality);
                SW.SWRowHeaderNocomp(FlxGrdQuality);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlxGrdQuality, FlxGrdQuality.Cols.Count, 13);
                SW.SWRowHeaderNocomp(FlxGrdQuality);
            }
        }

        private void FlxGrdProcess_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (FlxGrdProcess.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlxGrdProcess);
                    SW.SWRowHeaderNocomp(FlxGrdProcess);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(FlxGrdProcess);
                SW.SWRowHeaderNocomp(FlxGrdProcess);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlxGrdProcess, FlxGrdProcess.Cols.Count, 13);
                SW.SWRowHeaderNocomp(FlxGrdProcess);
            }
        }

        private void FlxGrdCost_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (FlxGrdCost.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlxGrdCost);
                    SW.SWRowHeaderNocomp(FlxGrdCost);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(FlxGrdCost);
                SW.SWRowHeaderNocomp(FlxGrdCost);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlxGrdCost, FlxGrdCost.Cols.Count, 13);
                SW.SWRowHeaderNocomp(FlxGrdCost);
            }
        }

        private void FlexGrdAAPQP_DoubleClick(object sender, EventArgs e)
        {
             int selectedRow = FlexGrdAAPQP.Row;
            
            if (FlexGrdAAPQP.ColSel == 1)
            {
                    Callsearch("APQP");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQPMeasurableScreen");
                    FrmV.Show(this);
           }
        }

    }
}

