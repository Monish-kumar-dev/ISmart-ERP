using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.IO;
using System.Data.SqlClient;
using System.Windows.Forms;
using System.Data.OleDb;
using Excel = Microsoft.Office.Interop.Excel;
using C1.Win.C1FlexGrid;
using System.Net;
using System.Net.Mail;
using System.Text.RegularExpressions;

namespace SWOT_MFG
{
    public partial class FrmProgramMaster : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult, StrTmpInc, ErrorResult;
        int IncNo;
        int _intIncNo;
        DataTable dt = new DataTable();
        DataSet dt1 = new DataSet();
        SqlConnection con;
        SqlCommand cmd;
        SqlDataReader TheReader;
        String FilePath = "";
        String UplodeFile = "";
        string FileExtension = "";


        public FrmProgramMaster()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            TxtPreparedBy.Text = MdlAuto.StrUserName;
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


       
        public void Callsearch(string _strOpt)
        {

            switch (_strOpt)
            {
               
                case "SEntryNo":
                    SW.SWComSearch("Select distinct ProgramName,Training from Tbl_ProgramMasterHD", "SEntryNo", "ProgramName", "Training", this, "", "Program Name", "Training", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

             
                case "ApprovedBy":
                        SW.SWComSearch("select distinct EmployeeCode,EmployeeName from Tbl_EmployeeMaster ", "ApprovedBy", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
            }
        }


        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            int selectedRow = FGrdProgram.Row;
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
              
                case "ApprovedBy":
                    
                    TxtApprovedBy.Text = FrmView.ListSubVar;
                    break;

                case "SEntryNo":
                    TxtSEntryNo.Text = FrmView.listvar;
                    break;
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

        private void InsertTable(String FlagType)
        {
            
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataTable DtData1 = new DataTable();
            DataTable DtAllocate1 = new DataTable();

            DataTable DtAllocateExam = new DataTable();
            DataTable DtDataExam = new DataTable();

           
            DataRow DRow = null;
            DataRow DRow1 = null;
            DtData.Columns.Add(new DataColumn("ProgramName", typeof(string)));
            DtData.Columns.Add(new DataColumn("DayName", typeof(string)));
            DtData.Columns.Add(new DataColumn("Day", typeof(string)));
            DtData.Columns.Add(new DataColumn("Topic", typeof(string)));
            DtData.Columns.Add(new DataColumn("Duration", typeof(string)));
            DtData.Columns.Add(new DataColumn("Concept", typeof(string)));
            DtData.Columns.Add(new DataColumn("Responsibility", typeof(string)));

            for (int i = 0; i < GrdSchedulr.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["DayName"] = Convert.ToString(GrdSchedulr[i + 1, 1]);
                DRow["Day"] = Convert.ToString(GrdSchedulr[i + 1, 2]);
                DRow["Topic"] = Convert.ToString(GrdSchedulr[i + 1, 3]);
                DRow["Duration"] = Convert.ToString(GrdSchedulr[i + 1, 4]);
                DRow["Concept"] = Convert.ToString(GrdSchedulr[i + 1, 5]);
                DRow["Responsibility"] = Convert.ToString(GrdSchedulr[i + 1, 6]);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            DtData1.Columns.Add(new DataColumn("AttachmentName", typeof(string)));
            DtData1.Columns.Add(new DataColumn("DrawingNoUpload", typeof(string)));
            DtData1.Columns.Add(new DataColumn("DrawingNoPreview", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Drawing", typeof(string)));


            for (int i = 0; i < GrdFeasibilityRev.Rows.Count - 1; i++)
            {
                DRow1 = DtData1.NewRow();
                DRow1["AttachmentName"] = Convert.ToString(GrdFeasibilityRev.Rows[i].Cells[0].Value);
                //if (Convert.ToString(GrdFeasibilityRev.Rows[i].Cells[3].Value) != "")
                //{
                   
                    //  DRow["DrawingNoPath"] = Convert.ToString(flowgrid.Rows[i].Cells[18].Value);
                    DRow1["Drawing"] = Convert.ToString(GrdFeasibilityRev.Rows[i].Cells[3].Value);
                //}
                //DRow1["DocUpload"] = Convert.ToString(GrdCustEnq.Rows[i].Cells[4].Value);

                DRow1["DrawingNoUpload"] = Convert.ToString(GrdFeasibilityRev.Rows[i].Cells[1].Value);
                DRow1["DrawingNoPreview"] = Convert.ToString(GrdFeasibilityRev.Rows[i].Cells[2].Value);
                //DRow1["Drawing"] = Convert.ToString(GrdFeasibilityRev.Rows[i].Cells[3].Value);
                DtData1.Rows.Add(DRow1);
                DtAllocate1 = DtData1;
            }

            DataRow DRowExam = null;
            DtDataExam.Columns.Add(new DataColumn("TypeOfQuestion", typeof(string)));
            DtDataExam.Columns.Add(new DataColumn("SINo", typeof(int)));
            for (int i = 0; i < c1FlexGrid1.Rows.Count - 1; i++)
            {
                DRowExam = DtDataExam.NewRow();
                DRowExam["TypeOfQuestion"] = Convert.ToString(c1FlexGrid1[i + 1, 1]);
                DRowExam["SINo"] = Convert.ToInt32(i + 1);
                DtDataExam.Rows.Add(DRowExam);
                DtAllocateExam = DtDataExam;
            }

            DtInsert = BL.InsertProgramMaster(TxtProgramName.Text,TxtProgram.Text, CmbTraining.Text,
                 TxtApprovedBy.Text,  SWOT_MFG.MdlAuto.StrUserName,
                FlagType, DtAllocate, DtAllocate1, TxtPreparedBy.Text, TxtPrgmDescription.Text, TxtExamTime.Text, TxtTotalMarks.Text, CmbTypeofTraining.Text, DtAllocateExam);

            StrErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                GrdSchedulr.Rows.Count = 1;
                GrdSchedulr.Rows.Count = 2;
                GrdFeasibilityRev.Rows.Clear();
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Training", "Program Master");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                CmbTraining.SelectedIndex = -1 ;
                c1FlexGrid1.Rows.Count = 1;
                c1FlexGrid1.Rows.Count = 2;

                TxtPreparedBy.Text = MdlAuto.StrUserName;
                CmbTypeofTraining.SelectedIndex = -1;
                // GrdDc.Rows.Count = 2;
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }
        private void FileCopy1(string filepath, string Item)
        {

            string PartNo = TxtProgramName.Text + '-' + Item;
                    string sp = filepath;
                    string[] sps;
                    sps = sp.Split(".".ToCharArray());
                    //String EnquiryNo = TxtAEnquiryNo.Text.Substring(sps[0].Length - 8, 5);


                    string fileName = PartNo;
                    //       +FileExtension;
                    string sourcePath = filepath;
                    string targetPath = System.IO.Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().Location) + "\\ProgramMaster";

                    string sourceFile = System.IO.Path.Combine(sourcePath);
                    UplodeFile = System.IO.Path.Combine(sourcePath);
                    string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                    if (!System.IO.Directory.Exists(targetPath))
                    {
                        System.IO.Directory.CreateDirectory(targetPath);
                    }
                    UplodeFile = destFile;
                    // flowgrid.Rows[i].Cells[18].Value = UplodeFile;
                    string ExsitFile = System.IO.Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().Location) + "\\ProgramMaster\\" + fileName + "." + sps.Last();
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
    
            
   
        private void BtnShow_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SWCntrlsClear(this);
                FillGrid();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
            SW.SWRowHeaderNoComp(FGrdProgram);
        }

        private void FillGrid()
        {
            DataTable Filldt = new DataTable();
            FGrdProgram.Rows.Count = 1;
            Filldt = BL.selectProgramMaster("Fill", "","","");


            // FlexGrdPurIndNo.Rows.Count = 1;
            if (Filldt.Rows.Count > 0)
            {
                for (int i = 0; i < Filldt.Rows.Count; i++)
                {
                    FGrdProgram.Rows.Add();

                    FGrdProgram[i + 1, 1] = Filldt.Rows[i]["ProgramName"].ToString();
                    FGrdProgram[i + 1, 2] = Filldt.Rows[i]["Training"].ToString();
                    FGrdProgram[i + 1, 3] = Filldt.Rows[i]["ProgramDurationDays"].ToString();

                }
            }
            SW.SWRowHeaderNoComp(FGrdProgram);
        }

        public void DisplayHeaderTable(String FlagType,String ProgramName)
        {
            try
            {
                DataTable DS = new DataTable();
                DS = BL.selectProgramMaster("SelectHd", ProgramName,"","");
                if (DS.Rows.Count > 0)
                {
                    TxtProgram.Text = DS.Rows[0]["ProgramDurationDays"].ToString();
                    if (TxtProgram.Text != "")
                    {
                        CmbDay.Items.Clear();
                        for (int i = 1; i <= Convert.ToDouble(TxtProgram.Text); i++)
                        {
                            CmbDay.Items.Add("Day" + i);
                        }
                    }
                    CmbTraining.Text = DS.Rows[0]["Training"].ToString();
                    TxtProgramName.Text = DS.Rows[0]["ProgramName"].ToString();
                    TxtPreparedBy.Text = DS.Rows[0]["PreparedBy"].ToString();
                    TxtApprovedBy.Text = DS.Rows[0]["ApprovedBy"].ToString();
                    TxtPrgmDescription.Text = Convert.ToString(DS.Rows[0]["ProgramDescription"]);
                    CmbTypeofTraining.Text = Convert.ToString(DS.Rows[0]["TypeofTraining"]);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDtTable(String FlagType, String ProgramName)
        {

            DataTable DT = new DataTable();
            GrdSchedulr.Rows.Count = 1;
            DT = BL.selectProgramMaster("SelectDt", ProgramName, "", "");
            for (int i = 0; i < DT.Rows.Count; i++)
            {
                GrdSchedulr.Rows.Add();
                GrdSchedulr[GrdSchedulr.Rows.Count - 1, 1] = DT.Rows[i]["DayName"].ToString();
                GrdSchedulr[GrdSchedulr.Rows.Count - 1, 2] = DT.Rows[i]["Day"].ToString();
                GrdSchedulr[GrdSchedulr.Rows.Count - 1, 3] = DT.Rows[i]["Topic"].ToString();
                GrdSchedulr[GrdSchedulr.Rows.Count - 1, 4] = Convert.ToString(DT.Rows[i]["Duration"]);
                GrdSchedulr[GrdSchedulr.Rows.Count - 1, 5] = Convert.ToString(DT.Rows[i]["Concept"]);
                GrdSchedulr[GrdSchedulr.Rows.Count - 1, 6] = Convert.ToString(DT.Rows[i]["Responsibility"]);
               
            }


            SW.SWRowHeaderNocomp(GrdSchedulr);
        }

        public void DisplayDtTable1(String FlagType,String ProgramName)
        {

            DataTable DT = new DataTable();
            GrdFeasibilityRev.Rows.Clear();
            DT = BL.selectProgramMaster("SelectProgramDuration", ProgramName, "", "");
            for (int i = 0; i < DT.Rows.Count; i++)
            {
                GrdFeasibilityRev.Rows.Add();
                GrdFeasibilityRev.Rows[i].Cells[0].Value = DT.Rows[i]["AttachmentName"].ToString();
                //GrdFeasibilityRev.Rows[i].Cells[1].Value = DT.Rows[i]["DrawingNoUpload"];
                //GrdFeasibilityRev.Rows[i].Cells[2].Value = DT.Rows[i]["DrawingNoPreview"];
                GrdFeasibilityRev.Rows[i].Cells[3].Value = DT.Rows[i]["Drawing"];

            }


            SW.SWRowHeaderNo(GrdFeasibilityRev);
        }
        public void DisplayDtTableQues(String FlagType, String ProgramName)
        {

            DataTable DT = new DataTable();;
            DT = BL.selectProgramMaster("SelectProgramQuestion", ProgramName, "", "");
            if (DT.Rows.Count > 0)
            {
                c1FlexGrid1.Rows.Count = 1;
            }
            else
            {
                if (c1FlexGrid1.Rows.Count == 1)
                {
                    c1FlexGrid1.Rows.Count = 1;
                    c1FlexGrid1.Rows.Count = 2;
                }
            }
            for (int i = 0; i < DT.Rows.Count; i++)
            {
                c1FlexGrid1.Rows.Add();
                c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 1] = DT.Rows[i]["TypeOfQuestion"].ToString();
            }
             SW.SWRowHeaderNocomp(c1FlexGrid1);
        }

        private void FGrdEquipG_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                int selectedRow = FGrdProgram.Row;
                if (FGrdProgram.MouseRow > 0)
                {
                    if (selectedRow >= 1)
                    {
                        if (Convert.ToString(FGrdProgram[selectedRow, 1]) != "")
                        {
                            if (FGrdProgram.ColSel == 8)
                            {
                                //if (SW.ChkReverseData("This Program", "Tbl_TrainingCalenderDt", "Program", Convert.ToString(FGrdProgram[selectedRow, 1]), "", "", "Training Calendar"))
                                //{
                                    StrAction = "Update";
                                    BtnSubmit.Text = "&Update";
                                    //string sp = (Convert.ToString(FGrdProgram[selectedRow, 2]));
                                    //string[] sps;
                                    //sps = sp.Split("/".ToCharArray());
                                    //TxtSEntryNo.Text = sps[0];
                                    DisplayHeaderTable("SelectHd", Convert.ToString(FGrdProgram[selectedRow, 1]));
                                    DisplayDtTable("SelectDt", Convert.ToString(FGrdProgram[selectedRow, 1]));
                                    DisplayDtTable1("SelectProgramDuration", Convert.ToString(FGrdProgram[selectedRow, 1]));
                                    DisplayDtTableQues("SelectProgramQuestion", Convert.ToString(FGrdProgram[selectedRow, 1]));
                                    //DisplayDtTable1("SelectProgramDuration", Convert.ToString(FGrdProgram[selectedRow, 1]));
                                    TbCtrlAPQP.SelectedTab = Add;
                                    SW.SetFunctionalrights("Training", "Program Master");
                                    SW.SWFormButtonStatus(this, "Update");
                                    TxtPreparedBy.Text = MdlAuto.StrUserName;
                                //}
                            }
                            else if (FGrdProgram.ColSel == 9)
                            {
                                StrAction = "Delete";
                                //string EntryNo = Convert.ToString(FGrdProgram[selectedRow, 2]);
                                //string TblEntryNo = SW.SWGet_Name("EntryNo", "Tbl_NETGHD", "EntryNo", EntryNo);
                                //if (EntryNo == TblEntryNo)
                                //{
                                if (SW.ChkReverseData("This Program", "Tbl_TrainingCalenderDt", "Program", Convert.ToString(FGrdProgram[selectedRow, 1]), "", "", "Training Calendar"))
                                     {
                                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        String StrDeleteErrorResult;
                                        DataTable DeleteDtData = new DataTable();
                                        DeleteDtData = BL.DeleteProgramMaster( "Delete",Convert.ToString(FGrdProgram[selectedRow, 1]),"","");
                                        StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);

                                        MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                        //DtData.Rows.Clear();
                                        FGrdProgram.Rows.Count = 1;
                                        FGrdProgram.Rows.Count = 2;
                                        SW.SWCntrlsClear(this);
                                        StrAction = "Save";
                                        SW.SWFormButtonStatus(this, "Save");
                                        FillGrid();
                                        TxtPreparedBy.Text = MdlAuto.StrUserName;
                                        SW.SetFunctionalrights("Training", "Program Master");
                                    }
                                    }
                                }
                                else
                                {
                                    //MessageBox.Show("This Entry Already Deleted", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    FillGrid();
                                    StrAction = "Save";
                                    SW.SWFormButtonStatus(this, "Save");
                                }
                            }
                        }
                    }
                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ClearControl()
        {
           //TxtEntryNo.Clear();
           //TxtAccYear.Clear();
           
        }

        private void FrmNETG_Activated(object sender, EventArgs e)
        {
            String Temp = "";
            
            if (Temp == "")
            {
                MdlAuto.StrUpate = "1";
            }
            else
            {
                MdlAuto.StrUpate = "1";
            }
            String Temp1 = "";
            
            if (Temp1 == "")
            {
                MdlAuto.StrDelete = "1";
            }
            else
            {
                MdlAuto.StrDelete = "1";
            }
        }

        private void FrmNETG_FormClosing(object sender, FormClosingEventArgs e)
        {
            e.Cancel = true;
            SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");
        }

        private void FrmNETG_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar == 13)
            {
                SW.SWFormKeyPress(this, e.KeyChar);
            }
            SW.EscapeEvent(this, e);
        }

        private void button1_Click(object sender, EventArgs e)
        {
            TxtSEntryNo.Clear();
            
            
        }

        private void TxtSEntryNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SEntryNo");
                FrmView fv = new FrmView(this, "ProgramMaster");
                fv.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                FrmView fv = new FrmView(this, "ProgramMaster");
                fv.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustomerCode_DoubleClick(object sender, EventArgs e)
        {
            //try
            //{
            //    Callsearch("Customer");
            //    FrmView fv = new FrmView(this, "ProgramMaster");
            //    fv.Show(this);
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProgramMaster");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProgramMaster");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustomerCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            //    {
            //        Callsearch("Customer");
            //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProgramMaster");
            //        FrmV.ShowDialog(this);
            //        e.Handled = true;
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
            char ch = e.KeyChar;
            if (!Char.IsDigit(ch) && ch != 8)
            {
                e.Handled = true;
            }
        }

        private void TxtCustomerCode_KeyDown(object sender, KeyEventArgs e)
        {
            //int keyCode = (int)Keys.F1;
            //if ((int)e.KeyCode == keyCode)
            //{
            //    Callsearch("Customer");
            //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProgramMaster");
            //    FrmV.ShowDialog(this);
            //}
            //else
            //{
            //    e.SuppressKeyPress = false;
            //}
        }

        private void TxtSEntryNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("SEntryNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProgramMaster");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("SEntryNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProgramMaster");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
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
                    //if (SW.SWFlxGridValidate(Flxtraining))
                    //{
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                        }
                    //}
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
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
                    SW.SetFunctionalrights("Training", "Program Master");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    GrdSchedulr.Rows.Count = 1;
                    GrdSchedulr.Rows.Count = 2;
                    GrdFeasibilityRev.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    //SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    //CodeGen();
                    SW.SWRowHeaderNo(GrdFeasibilityRev);
                    SW.SWRowHeaderNocomp(GrdSchedulr);
                    TxtPreparedBy.Text = MdlAuto.StrUserName;
                    CmbTypeofTraining.SelectedIndex = -1;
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

        private void TbCtrlAPQP_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlAPQP.SelectedTab.Text == "Edit")
                {
                    FGrdProgram.Rows.Count = 1;
                    c1FlexGrid1.Rows.Count = 1;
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
                        FGrdProgram.Rows.Count = 1;
                        c1FlexGrid1.Rows.Count = 1;
                        SW.SWCntrlsClear(this);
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
            SW.SWRowHeaderNoComp(FGrdProgram);
           
        }

        private void FlexGrdNet_DoubleClick(object sender, EventArgs e)
        {
            
              
        }

        private void FlexGrdNet_KeyDown(object sender, KeyEventArgs e)
        {
          
        }

        private void BtnGet_Click(object sender, EventArgs e)
        {
            FGrdProgram.Rows.Count = 1;

            DataTable DS = new DataTable();
            DS = BL.selectProgramMaster("Get",TxtSEntryNo.Text,"","" );
            int row = DS.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    FGrdProgram.Rows.Add();
                    // FlexAppotEdit[i + 1, 0] = DS.Rows[i]["RowNumber"].ToString();
                    FGrdProgram[i + 1, 1] = DS.Rows[i]["ProgramName"].ToString();
                    FGrdProgram[i + 1, 2] = DS.Rows[i]["Training"].ToString();
                    FGrdProgram[i + 1, 3] = DS.Rows[i]["ProgramDurationDays"].ToString();
      
                }
            }
            SW.SWRowHeaderNocomp(FGrdProgram);
        }

        private void TxtPartNo_DoubleClick(object sender, EventArgs e)
        {
            //try
            //{
            //    Callsearch("Part");
            //    FrmView fv = new FrmView(this, "ProgramMaster");
            //    fv.Show(this);
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtPartNo_KeyDown(object sender, KeyEventArgs e)
        {
            //int keyCode = (int)Keys.F1;
            //if ((int)e.KeyCode == keyCode)
            //{
            //    Callsearch("Part");
            //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProgramMaster");
            //    FrmV.ShowDialog(this);
            //}
            //else
            //{
            //    e.SuppressKeyPress = false;
            //}
        }

        private void TxtPartNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            //    {
            //        Callsearch("Part");
            //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProgramMaster");
            //        FrmV.ShowDialog(this);
            //        e.Handled = true;
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}

        
        }

        private void FrmNETG_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);

                SW.SWRowHeaderNoComp(GrdSchedulr);
                SW.SWRowHeaderNo(GrdFeasibilityRev);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                // FillGrid();
                SW.SetFunctionalrights("Training", "Program Master");
                TxtPreparedBy.Text = MdlAuto.StrUserName;
                GrdSchedulr.Cols[1].Editor = CmbDay;
                GrdSchedulr.Rows[0].AllowMerging = true;
                c1FlexGrid1.Rows.Count = 1;
                c1FlexGrid1.Rows.Count = 2;

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtApprovedBy_DoubleClick(object sender, EventArgs e)
        {

            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("ApprovedBy");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProgramMaster");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtApprovedBy_KeyDown(object sender, KeyEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {

                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("ApprovedBy");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProgramMaster");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
        }

        private void label2_Click(object sender, EventArgs e)
        {

        }

        private void FlexGrdNet_Click(object sender, EventArgs e)
        {
            
        }

        private void GrdSchedulr_KeyDown(object sender, KeyEventArgs e)
        {
            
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

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdFeasibilityRev_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdFeasibilityRev.CurrentCell.ColumnIndex == 1)
            {

                if (Convert.ToString(GrdFeasibilityRev.CurrentRow.Cells[0].Value) != "")
                {
                    DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
                    if (result == DialogResult.OK) // Test result.
                    {
                        string file = openFileDialog1.FileName;
                        String filename = DialogResult.ToString();
                        GrdFeasibilityRev.CurrentRow.Cells[3].Value = file;
                        FileExtension = Path.GetExtension(Convert.ToString(GrdFeasibilityRev.CurrentRow.Cells[3].Value));
                        String Path1 = Convert.ToString(GrdFeasibilityRev.CurrentRow.Cells[3].Value);
                        string item = Convert.ToString(GrdFeasibilityRev.CurrentRow.Cells[0].Value);
                        FileCopy1(Path1, item);
                        GrdFeasibilityRev.CurrentRow.Cells[3].Value = UplodeFile;


                    }
                }
            }


            else if (GrdFeasibilityRev.CurrentCell.ColumnIndex == 2)
            {

                if (Convert.ToString(GrdFeasibilityRev.CurrentRow.Cells[0].Value) != "")
                {
                    //if (BtnSubmit.Text == "&Update")
                    //{
                    if (Convert.ToString(GrdFeasibilityRev.CurrentRow.Cells[3].Value) != "")
                    {
                        System.Diagnostics.Process.Start(Convert.ToString(GrdFeasibilityRev.CurrentRow.Cells[3].Value));
                    }
                    //   }
                }

            }
        }

        private void GrdSchedulr_KeyDown_1(object sender, KeyEventArgs e)
        {
            try
            {

                if (e.KeyCode == Keys.F2)
                {
                    if (GrdSchedulr.Rows.Count > 1)
                    {
                        SW.C1RowDelete(GrdSchedulr);
                        SW.SWRowHeaderNocomp(GrdSchedulr);
                    }
                }
                if (e.KeyCode == Keys.Delete)
                {
                    int Row = GrdSchedulr.RowSel;
                    int Col = GrdSchedulr.ColSel;

                    GrdSchedulr.Clear(ClearFlags.Content, Row, Col);

                }
                else if (e.KeyCode == Keys.F3)
                {
                    SW.C1RowInsert(GrdSchedulr);
                    SW.SWRowHeaderNocomp(GrdSchedulr);
                }
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWFlexLastColRowGen(GrdSchedulr, GrdSchedulr.Cols.Count, 13);
                }
                SW.SWRowHeaderNocomp(GrdSchedulr);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtProgram_Leave(object sender, EventArgs e)
        {
            if (TxtProgram.Text != "")
            {
                CmbDay.Items.Clear();
                for (int i = 1; i <= Convert.ToInt64(TxtProgram.Text); i++)
                {
                    CmbDay.Items.Add("Day" + i);
                }
            }
            
        }

        private void GrdSchedulr_SetupEditor(object sender, RowColEventArgs e)
        {
            GrdSchedulr.Cols[1].Editor = CmbDay;
        }

        private void GrdSchedulr_Enter(object sender, EventArgs e)
        {
            GrdSchedulr.Cols[1].Editor = CmbDay;
        }

        private void TxtExamTime_Validating(object sender, CancelEventArgs e)
        {
          
        }

        private void TxtExamTime_KeyPress(object sender, System.Windows.Forms.KeyPressEventArgs e)
        {
            //try
            //{
            //    if (StrAction == "Save")
            //    {
            //        int keyascii = 0;
            //        keyascii = Convert.ToInt32(e.KeyChar);
            //        if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
            //        {
            //            if (SW.SWDateChar(keyascii) != 0)
            //            {
            //                e.Handled = true;
            //                SW.SWTime(keyascii, TxtExamTime);
            //            }
            //            else
            //            {
            //                e.Handled = true;
            //            }
            //        }
            //        else
            //        {
            //            e.Handled = false;
            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
            char ch = e.KeyChar;
            if (!Char.IsDigit(ch) && ch != 8)
            {
                e.Handled = true;
            }
        }

        private void TxtExamTime_Leave(object sender, EventArgs e)
        {
            //if (TxtExamTime.Text != "")
            //{
            //    System.Text.RegularExpressions.Regex rTime = new System.Text.RegularExpressions.Regex(@"[0-2][0-9]\:[0-6][0-9]");
            //    if (TxtExamTime.Text.Length > 0)
            //    {
            //        if (!rTime.IsMatch(TxtExamTime.Text))
            //        {
            //            MessageBox.Show("Please provide the time in hh:mm format", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            //            TxtExamTime.Clear();
            //            TxtExamTime.Focus();
            //        }
            //    }
            //}
        }

        private void TxtApprovedBy_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtApprovedBy_KeyPress(object sender, System.Windows.Forms.KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                    {
                        Callsearch("ApprovedBy");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProgramMaster");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTotalMarks_KeyPress(object sender, System.Windows.Forms.KeyPressEventArgs e)
        {
            char ch = e.KeyChar;
            if (!Char.IsDigit(ch) && ch != 8)
            {
                e.Handled = true;
            }
        }

        private void TxtProgramName_Leave(object sender, EventArgs e)
        {
            if (StrAction == "Save")
            {
                if (TxtProgramName.Text != "")
                {
                    if (SW.ChkRepeatData("Tbl_programmasterhd", "ProgramName", TxtProgramName.Text))
                    {

                    }
                    else
                    {
                        TxtProgramName.Clear();
                        TxtProgramName.Focus();
                    }

                }
            }
            DataTable dt1 = new DataTable();
            dt1 = BL.selectProgramMaster("AutoCompleteProgramName", "", "", "");
            if (dt1.Rows.Count > 0)
            {
                SW.SWSetAutoCompleteTextBox(TxtProgramName, dt1);
            }
        }

        private void TxtProgramName_TextChanged(object sender, EventArgs e)
        {
            
        }

        private void GrdFeasibilityRev_CellEndEdit(object sender, System.Windows.Forms.DataGridViewCellEventArgs e)
        {
            try
            {
                if (e.ColumnIndex == 0)

                    for (int row = 0; row < GrdFeasibilityRev.Rows.Count - 1; row++)
                    {

                        if (GrdFeasibilityRev.Rows[row].Cells[0].Value != null &&
                            row != e.RowIndex &&
                             GrdFeasibilityRev.Rows[row].Cells[0].Value.Equals(GrdFeasibilityRev.Rows[e.RowIndex].Cells[e.ColumnIndex].Value))
                        {

                            MessageBox.Show("This Attachment Name Already Exist");
                            GrdFeasibilityRev.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "";
                            return;

                        }
                        else
                        {

                            //Add To datagridview

                        }

                    }
            }
            catch (Exception ex)
            {

            }
           
        }

        private void GrdFeasibilityRev_CellLeave(object sender, System.Windows.Forms.DataGridViewCellEventArgs e)
        {
            //if (GrdFeasibilityRev.RowCount > 1)
            //{
            //    if (GrdFeasibilityRev.CurrentCell.ColumnIndex == 0 || GrdFeasibilityRev.CurrentCell.ColumnIndex == 1)
            //    {
            //        if (SW.SWGridCheckReapted(GrdFeasibilityRev, Convert.ToString(GrdFeasibilityRev.CurrentRow.Cells[0].Value), 0))
            //        {
            //        }
            //        else
            //        {
            //            MessageBox.Show("BinNo Already Exists", SW.strCompanyName);
            //        }
            //    }
            //}
            try
            {
                if (e.ColumnIndex == 0)

                    for (int row = 0; row < GrdFeasibilityRev.Rows.Count - 1; row++)
                    {

                        if (GrdFeasibilityRev.Rows[row].Cells[0].Value != null &&
                            row != e.RowIndex &&
                             GrdFeasibilityRev.Rows[row].Cells[0].Value.Equals(GrdFeasibilityRev.Rows[e.RowIndex].Cells[e.ColumnIndex].Value))
                        {

                            MessageBox.Show("This Attachment Name Already Exist");
                            GrdFeasibilityRev.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "";
                            return;

                        }
                        else
                        {

                            //Add To datagridview

                        }

                    }
            }
            catch (Exception ex)
            {

            }
        }

        private void c1FlexGrid1_KeyDown(object sender, System.Windows.Forms.KeyEventArgs e)
        {
            try
            {

                if (e.KeyCode == Keys.F2)
                {
                    if (c1FlexGrid1.Rows.Count > 1)
                    {
                        SW.C1RowDelete(c1FlexGrid1);
                        SW.SWRowHeaderNocomp(c1FlexGrid1);
                    }
                }
                if (e.KeyCode == Keys.Delete)
                {
                    int Row = c1FlexGrid1.RowSel;
                    int Col = c1FlexGrid1.ColSel;

                    c1FlexGrid1.Clear(ClearFlags.Content, Row, Col);

                }
                else if (e.KeyCode == Keys.F3)
                {
                    SW.C1RowInsert(c1FlexGrid1);
                    SW.SWRowHeaderNocomp(c1FlexGrid1);
                }
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWFlexLastColRowGen(c1FlexGrid1, c1FlexGrid1.Cols.Count, 13);
                }
                SW.SWRowHeaderNocomp(c1FlexGrid1);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
     
    }
}