using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;
using System.Data.OleDb;
using System.IO;
using System.Data.SqlClient;
namespace SWOT_MFG
{
    public partial class FrmOperationStandard : Form
    {
        SWOTCommon SW = new SWOTCommon();
        DbLayer db = new DbLayer();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        int _intIncNo;
        String TmpInc;
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;
        SqlCommand cmd;
        DataTable dt = new DataTable();
        DataTable DtInsert = new DataTable();
        DataTable DtData1 = new DataTable();
        DataTable DtData = new DataTable();
        DataRow DRow1;
        String FilePath = "";
        SqlDataAdapter sda;
        SqlDataReader dr;

        public FrmOperationStandard()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            TxtPreparedName.Text = MdlAuto.StrUserName;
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

        private void FrmOperationStandard_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                TxtLocationCode.Focus();
                CodeGen();
                SW.SWRowHeaderNocomp(FGrdPPSCheck);
                SW.SWRowHeaderNocomp(FGrdTCFrequency);
                SW.SWRowHeaderNocomp(FGrdQCSCheck);
                SW.SWRowHeaderNocomp(FGrdWrkProcedure);
                chkRev.Visible = false;
                //groupBox2.Visible = false;
                LblRev.Visible = false;
                LblRevDate.Visible = false;
                LblRevision.Visible = false;
                TxtRevNo.Visible = false;
                TxtRevDt.Visible = false;
                TxtDescription3.Visible = false;
                groupBox2.Visible = false;
                
                //SW.SetFunctionalrights("NPD", "APQP");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                // FillGrid();
                TxtLocationCode.Focus();
                TxtPreparedName.Text = MdlAuto.StrUserName;
                
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmOperationStandard_FormClosing(object sender, FormClosingEventArgs e)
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
                
                SW.SetFunctionalrights("TS", "Process Input");
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                _intIncNo = SW.SWGetMaxCode("Tbl_NPDOperationHd", "IncNo", "LocationCode", "Accyear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                TxtEntryNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                TmpInc = Convert.ToString(String.Format("{0:D5}", _intIncNo));
                TxtEntryNo.Text = TmpInc.ToString();
                DTPEntryDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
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
                string photo;
                photo = OpenFileDialog.FileName; ;
                pictureBox1.ImageLocation = photo.ToString();
                pictureBox1.SizeMode = PictureBoxSizeMode.StretchImage;
                string filename = photo;
                byte[] imageByte = System.IO.File.ReadAllBytes(filename);


            if (StrAction == "Save")
            {
                CodeGen();
            }

            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtData1 = new DataTable();
            DataTable DtData2 = new DataTable();
            DataTable DtData3 = new DataTable();
           
           
            DataTable DtAllocate = new DataTable();
            DataTable DtAllocate1 = new DataTable();
            DataTable DtAllocate2 = new DataTable();
            DataTable DtAllocate3 = new DataTable();
           
            String com = TxtLocationCode.Text + TxtEntryNo.Text + '/' + TxtAccYear.Text;
            DataRow DRow = null;
            DataRow DRow1 = null;
            DataRow DRow2 = null;
            DataRow DRow3 = null;

            DtData.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("ProcessParameter", typeof(string)));
            DtData.Columns.Add(new DataColumn("Specification", typeof(string)));
            DtData.Columns.Add(new DataColumn("Guage", typeof(string)));
            DtData.Columns.Add(new DataColumn("ChkFreq", typeof(string)));
            DtData.Columns.Add(new DataColumn("Tool", typeof(string)));
            DtData.Columns.Add(new DataColumn("Resp", typeof(string)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));

            for (int i = 0; i < FGrdPPSCheck.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["EntryNo"] = Convert.ToString(com);
                DRow["ProcessParameter"] = Convert.ToString(FGrdPPSCheck[i + 1, 1]);
                DRow["Specification"] = Convert.ToString(FGrdPPSCheck[i + 1, 2]);
                DRow["Guage"] = Convert.ToString(FGrdPPSCheck[i + 1, 3]);
                DRow["ChkFreq"] = Convert.ToString(FGrdPPSCheck[i + 1, 4]);
                DRow["Tool"] = Convert.ToString(FGrdPPSCheck[i + 1, 5]);
                DRow["Resp"] = Convert.ToString(FGrdPPSCheck[i + 1, 6]);
                DRow["Remarks"] = Convert.ToString(FGrdPPSCheck[i + 1, 7]);
                DRow["SINo"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }


            DtData1.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData1.Columns.Add(new DataColumn("WorkingProcedure", typeof(string)));
            DtData1.Columns.Add(new DataColumn("SINO", typeof(int)));

            for (int i = 0; i < FGrdWrkProcedure.Rows.Count - 1; i++)
            {
                DRow1 = DtData1.NewRow();
                DRow1["EntryNo"] = Convert.ToString(com);
                DRow1["WorkingProcedure"] = Convert.ToString(FGrdWrkProcedure[i + 1, 1]);
                DRow1["SINo"] = Convert.ToInt32(i + 1);
                DtData1.Rows.Add(DRow1);
                DtAllocate1 = DtData1;
            }

            DtData2.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData2.Columns.Add(new DataColumn("ToolDescription", typeof(string)));
            DtData2.Columns.Add(new DataColumn("Specification", typeof(string)));
            DtData2.Columns.Add(new DataColumn("ChangeFreq", typeof(string)));
            DtData2.Columns.Add(new DataColumn("Tool", typeof(string)));
            DtData2.Columns.Add(new DataColumn("Resp", typeof(string)));
            DtData2.Columns.Add(new DataColumn("Remarks", typeof(string)));
            DtData2.Columns.Add(new DataColumn("SINO", typeof(int)));


            for (int i = 0; i < FGrdTCFrequency.Rows.Count - 1; i++)
            {
                DRow2 = DtData2.NewRow();
                DRow2["EntryNo"] = Convert.ToString(com);
                DRow2["ToolDescription"] = Convert.ToString(FGrdTCFrequency[i + 1, 1]);
                DRow2["Specification"] = Convert.ToString(FGrdTCFrequency[i + 1, 2]);
                DRow2["ChangeFreq"] = Convert.ToString(FGrdTCFrequency[i + 1, 3]);
                DRow2["Tool"] = Convert.ToString(FGrdTCFrequency[i + 1, 4]);
                DRow2["Resp"] = Convert.ToString(FGrdTCFrequency[i + 1, 5]);
                DRow2["Remarks"] = Convert.ToString(FGrdTCFrequency[i + 1, 6]);
                DRow2["SINo"] = Convert.ToInt32(i + 1);
                DtData2.Rows.Add(DRow2);
                DtAllocate2 = DtData2;
            }



            DtData3.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData3.Columns.Add(new DataColumn("Process", typeof(string)));
            DtData3.Columns.Add(new DataColumn("Specification", typeof(string)));
            DtData3.Columns.Add(new DataColumn("Guage", typeof(string)));
            DtData3.Columns.Add(new DataColumn("ChkFreq", typeof(string)));
            DtData3.Columns.Add(new DataColumn("Class", typeof(string)));
            DtData3.Columns.Add(new DataColumn("Tool", typeof(string)));
            DtData3.Columns.Add(new DataColumn("Resp", typeof(string)));
            DtData3.Columns.Add(new DataColumn("Remarks", typeof(string)));
            DtData3.Columns.Add(new DataColumn("SINO", typeof(int)));

            for (int i = 0; i < FGrdQCSCheck.Rows.Count - 1; i++)
            {
                DRow3 = DtData3.NewRow();
                DRow3["EntryNo"] = Convert.ToString(com);
                DRow3["Process"] = Convert.ToString(FGrdQCSCheck[i + 1, 1]);
                DRow3["Specification"] = Convert.ToString(FGrdQCSCheck[i + 1, 2]);
                DRow3["Guage"] = Convert.ToString(FGrdQCSCheck[i + 1, 3]);
                DRow3["ChkFreq"] = Convert.ToString(FGrdQCSCheck[i + 1, 4]);
                DRow3["Class"] = Convert.ToString(FGrdQCSCheck[i + 1, 5]);
                DRow3["Tool"] = Convert.ToString(FGrdQCSCheck[i + 1, 6]);
                DRow3["Resp"] = Convert.ToString(FGrdQCSCheck[i + 1, 7]);
                DRow3["Remarks"] = Convert.ToString(FGrdQCSCheck[i + 1, 8]);
                DRow3["SINo"] = Convert.ToInt32(i + 1);
                DtData3.Rows.Add(DRow3);
                DtAllocate3 = DtData3;
            }
            String sChkScheduleFlag;
            if (chkRev.Checked == true)
            {
                sChkScheduleFlag = "1";
            }
            else
            {
                sChkScheduleFlag = "0";
            }



            DtInsert = BL.InsertNPDOperation(TxtLocationCode.Text, com.ToString(), TxtAccYear.Text, TxtCustCode.Text, TxtPartNo.Text, TxtProcessCode.Text, TxtProcessName.Text,
                TxtMachineCode.Text,
                TxtMachineName.Text, TxtShop_line.Text, TxtRawMaterial.Text, TxtPreparedName.Text, TmpInc, SWOT_MFG.MdlAuto.StrUserName,
                TxtCheckedName.Text, TxtValidatedName.Text, TxtSOPNo.Text, sChkScheduleFlag, TxtRevNo.Text, TxtDescription3.Text, TxtRevDt.Text,
                (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), FlagType, DtAllocate,
                DtAllocate1, DtAllocate2, DtAllocate3, TxtCustName.Text, TxtLocationName.Text, TxtPartName.Text, imageByte);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                FGrdPPSCheck.Rows.Count = 1;
                FGrdTCFrequency.Rows.Count = 1;
                FGrdQCSCheck.Rows.Count = 1;
                FGrdWrkProcedure.Rows.Count = 1;
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtLocationCode.Focus();
                FillGrid();
                CodeGen();
                chkRev.Visible = false;
                TxtPreparedName.Text = MdlAuto.StrUserName;
                pictureBox1.Image = null;
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void FillGrid()
        {
            FlexEditPLCP.Rows.Count = 1;
            DataSet DS = new DataSet();
            DS = BL.selectNPDOperation("Fill", "", "", "", "", "", DTPEFrom.Text, DTPETo.Text);
       
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    FlexEditPLCP.Rows.Add();
                    //GrdSProcessInput.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                    FlexEditPLCP[i + 1, 1] = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                    FlexEditPLCP[i + 1, 2] = Convert.ToDateTime(DS.Tables[0].Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                    FlexEditPLCP[i + 1, 3] = DS.Tables[0].Rows[i]["CustomerCode"].ToString();
                    FlexEditPLCP[i + 1, 4] = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", DS.Tables[0].Rows[i]["CustomerCode"].ToString());

                }
            }
            SW.SWRowHeaderNoComp(FlexEditPLCP);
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
                    if (chkRev.Checked == false)
                    {
                        MessageBox.Show("Please Tick the Revision Checkbox", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                        return;
                    }

                    if (TxtRevNo.Text != "")
                    {
                        if (TxtDescription3.Text == "")
                        {
                            MessageBox.Show("RevisionReason  should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                            TxtDescription3.Focus();
                            return;
                        }
                    }
                }
                if (TxtLocationCode.Text == "")
                {
                    MessageBox.Show("Location Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtLocationCode.Focus();
                    return;
                }
                if (TxtCustCode.Text == "")
                {
                    MessageBox.Show("CustomerCode Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtCustCode.Focus();
                    return;
                }
                if (TxtPartNo.Text == "")
                {
                    MessageBox.Show("PartNo Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtPartNo.Focus();
                    return;
                }
                if (TxtProcessCode.Text == "")
                {
                    MessageBox.Show("ProcessCode Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtProcessCode.Focus();
                    return;
                }
                //if (PictureBox.Text == "")
                //{
                //    MessageBox.Show("PictureBox not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                //    TxtLocationCode.Focus();
                //    return;
                //}
                else
                {
                    //if (SW.ValidateForm(this))
                    //{
                        if (SW.SWFlxGridValidate(FGrdPPSCheck))
                        {
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                            }
                        }
                    ////}
                }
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
                TxtELocationCode.Clear();
                TxtECustCode.Clear();
                TxtEPartNo.Clear();
                TxtEOperationCode.Clear();
                TxtELocationName.Clear();
                TxtECustName.Clear();
                TxtEPartName.Clear();
                TxtEOperationName.Clear();
                TxtEEntryNo.Clear();
                TxtELocationCode.Focus();
                TxtECustCode.Focus();
                TxtEPartNo.Focus();
                TxtEOperationCode.Focus();
                FillGrid();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
            SW.SWRowHeaderNoComp(FlexEditPLCP);
        }


        public void DisplayHeaderTable(String EntryNo)
        {
            DataSet DS = new DataSet();
            DS = BL.selectNPDOperation("SelectHd",EntryNo,"" ,"","","","","");
            if (DS.Tables[0].Rows.Count > 0)
            {
                if (Convert.ToString(DS.Tables[0].Rows[0]["EntryDate"]) == "")
                {
                    DTPEntryDate.Text = "";
                }
                else
                {
                    DTPEntryDate.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["EntryDate"]).ToString("dd/MM/yyyy");
                }
                TxtLocationCode.Text = DS.Tables[0].Rows[0]["LocationCode"].ToString();
                TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                TxtAccYear.Text = DS.Tables[0].Rows[0]["AccYear"].ToString();
                //  TxtEntryNo.Text = DS.Tables[0].Rows[0]["EntryNo"].ToString();
                TxtPartNo.Text = DS.Tables[0].Rows[0]["PartNo"].ToString();
                TxtPartName.Text = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DS.Tables[0].Rows[0]["PartNo"].ToString());
                TxtCustCode.Text = DS.Tables[0].Rows[0]["CustomerCode"].ToString();
                TxtCustName.Text = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", DS.Tables[0].Rows[0]["CustomerCode"].ToString());
                TxtProcessCode.Text = DS.Tables[0].Rows[0]["ProcessCode"].ToString();
                TxtProcessName.Text = DS.Tables[0].Rows[0]["ProcessName"].ToString();
                TxtMachineCode.Text = DS.Tables[0].Rows[0]["MachineCode"].ToString();
                TxtMachineName.Text = DS.Tables[0].Rows[0]["MachineName"].ToString();
                TxtShop_line.Text = DS.Tables[0].Rows[0]["Line"].ToString();
                TxtRawMaterial.Text = DS.Tables[0].Rows[0]["RawMaterial"].ToString();
                TxtPreparedName.Text = DS.Tables[0].Rows[0]["PreparedBy"].ToString();
                TxtCheckedName.Text = DS.Tables[0].Rows[0]["CheckedBy"].ToString();
                TxtValidatedName.Text = DS.Tables[0].Rows[0]["ApprovedBy"].ToString();
                TxtSOPNo.Text = DS.Tables[0].Rows[0]["SOPNo"].ToString();
                //if (Convert.ToString(DS.Tables[0].Rows[0]["Rev"]).ToString() == "1")
                //{
                //    chkRev.Checked = true;
                //}
                //else
                //{
                //    chkRev.Checked = false;
                //}
                ////TxtRevNo.Text = DS.Tables[0].Rows[0]["RevisionNo"].ToString();
                //TxtDescription3.Text = DS.Tables[0].Rows[0]["RevReason"].ToString();
                //if (Convert.ToString(DS.Tables[0].Rows[0]["RevDate"]) == "")
                //{
                //    TxtRevDt.Text = "";
                //}
                //else
                //{
                //    TxtRevDt.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["RevDate"]).ToString("dd/MM/yyyy");
                //}
                MemoryStream ms = new MemoryStream((byte[])DS.Tables[0].Rows[0]["Imagebyte"]);
                pictureBox1.Image = new Bitmap(ms);
                //if (Convert.ToString(DS.Tables[0].Rows[0]["ImagePath"]) != "")
                //{

                //    byte[] toBytes = Encoding.ASCII.GetBytes(Convert.ToString(DS.Tables[0].Rows[0]["ImagePath"]));
                //    Image img1 = byteArrayToImage(toBytes);
                //    pictureBox1.Image = img1;
                //    //pictureBox1.ImageLocation = Path.GetDirectoryName(Application.ExecutablePath) + "\\Photos\\" + DS.Tables[0].Rows[0]["ImagePath"].ToString();
                //    //pictureBox1.SizeMode = PictureBoxSizeMode.StretchImage;
                //}  
                chkRev.Visible = true;

            }
        }

        public Image byteArrayToImage(byte[] byteArrayIn)
        {
            using (MemoryStream mStream = new MemoryStream(byteArrayIn))
            {
                return Image.FromStream(mStream);
            }
        }

        public void DisplayDtTable(String EntryNo)
        {
            FGrdPPSCheck.Rows.Count = 1;
            DataSet DS = new DataSet();
            DS = BL.selectNPDOperation("SelectDt", EntryNo, "", "", "", "","","");
          
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    FGrdPPSCheck.Rows.Add();
                    FGrdPPSCheck[i + 1, 1] = DS.Tables[0].Rows[i]["ProcessParameter"].ToString();
                    FGrdPPSCheck[i + 1, 2] = DS.Tables[0].Rows[i]["Specification"].ToString();
                    FGrdPPSCheck[i + 1, 3] = DS.Tables[0].Rows[i]["Guage"].ToString();
                    FGrdPPSCheck[i + 1, 4] = DS.Tables[0].Rows[i]["ChkFreq"].ToString();
                    FGrdPPSCheck[i + 1, 5] = DS.Tables[0].Rows[i]["Tool"].ToString();
                    FGrdPPSCheck[i + 1, 6] = DS.Tables[0].Rows[i]["Resp"].ToString();
                    FGrdPPSCheck[i + 1, 7] = DS.Tables[0].Rows[i]["Remarks"].ToString();
                }
            }
            SW.SWRowHeaderNoComp(FGrdPPSCheck);
        }

        public void DisplayDtTable1(String EntryNo)
        {
            FGrdWrkProcedure.Rows.Count = 1;
            DataSet DS = new DataSet();
            DS = BL.selectNPDOperation("SelectWorkingDt", EntryNo, "", "", "", "","","");
          
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    FGrdWrkProcedure.Rows.Add();
                    FGrdWrkProcedure[i + 1, 1] = DS.Tables[0].Rows[i]["WorkingProcedure"].ToString();
                   
                }
            }
            SW.SWRowHeaderNoComp(FGrdWrkProcedure);
        }


        public void DisplayDtTable2(String EntryNo)
        {
            FGrdTCFrequency.Rows.Count = 1;
            DataSet DS = new DataSet();
            DS = BL.selectNPDOperation("SelectToolChangeDt", EntryNo, "", "", "", "","","");
           
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    FGrdTCFrequency.Rows.Add();
                    FGrdTCFrequency[i + 1, 1] = DS.Tables[0].Rows[i]["ToolDescription"].ToString();
                    FGrdTCFrequency[i + 1, 2] = DS.Tables[0].Rows[i]["Specification"].ToString();
                    FGrdTCFrequency[i + 1, 3] = DS.Tables[0].Rows[i]["ChangeFreq"].ToString();
                    FGrdTCFrequency[i + 1, 4] = DS.Tables[0].Rows[i]["Tool"].ToString();
                    FGrdTCFrequency[i + 1, 5] = DS.Tables[0].Rows[i]["Resp"].ToString();
                    FGrdTCFrequency[i + 1, 6] = DS.Tables[0].Rows[i]["Remarks"].ToString();
                    
                }
            }
            SW.SWRowHeaderNoComp(FGrdTCFrequency);
        }

        public void DisplayDtTable3(String EntryNo)
        {
            FGrdQCSCheck.Rows.Count = 1;
            DataSet DS = new DataSet();
            DS = BL.selectNPDOperation("SelectQualityDt", EntryNo, "", "", "", "","","");
           
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    FGrdQCSCheck.Rows.Add();
                    FGrdQCSCheck[i + 1, 1] = DS.Tables[0].Rows[i]["Process"].ToString();
                    FGrdQCSCheck[i + 1, 2] = DS.Tables[0].Rows[i]["Specification"].ToString();
                    FGrdQCSCheck[i + 1, 3] = DS.Tables[0].Rows[i]["Guage"].ToString();
                    FGrdQCSCheck[i + 1, 4] = DS.Tables[0].Rows[i]["ChkFreq"].ToString();
                    FGrdQCSCheck[i + 1, 5] = DS.Tables[0].Rows[i]["Class"].ToString();
                    FGrdQCSCheck[i + 1, 6] = DS.Tables[0].Rows[i]["Tool"].ToString();
                    FGrdQCSCheck[i + 1, 7] = DS.Tables[0].Rows[i]["Resp"].ToString();
                    FGrdQCSCheck[i + 1, 8] = DS.Tables[0].Rows[i]["Remarks"].ToString();
                   

                }
            }
            SW.SWRowHeaderNoComp(FGrdQCSCheck);
        }

        private void FrmOperationStandard_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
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

        private void TxtEEntryNo_TextChanged(object sender, EventArgs e)
        {
           
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Location":

                        SW.SWComSearch("select distinct LocationCode,Locationname from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    //case "Part":
                    //    SW.SWComSearch("Select distinct b.ItemCode,a.ItemName,b.CustomerCode,c.CustomerName from Tbl_ItemHd a,Tbl_NpdPartMaster b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and b.CustomerCode=c.CustomerCode and b.ItemCode not in (select distinct d.PartNo from Tbl_NPDOperationHd d where b.ItemCode=d.PartNo)", "Part", "b.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerCode", "Customer Code", "c.CustomerName", "Customer Name", "", "", "", "", "", "", "", 0, "");
                    //    break;
                    case "Part":
                        SW.SWComSearch("Select distinct b.ItemCode,a.ItemName,b.CustomerCode,c.CustomerName from Tbl_ItemHd a,Tbl_NpdPartMaster b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and b.CustomerCode=c.CustomerCode", "Part", "b.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerCode", "Customer Code", "c.CustomerName", "Customer Name", "", "", "", "", "", "", "", 0, "");
                        //SW.SWComSearch("Select distinct  d.ItemCode,c.ItemName ,d.CustomerCode ,e.CustomerName from Tbl_ItemHd c, Tbl_NpdPartMaster d , Tbl_CustomerHt e,Tbl_NPDProcessFlowChartHd H,Tbl_NPDProcessFlowChartDt J  where c.ItemCode=d.ItemCode and d.CustomerCode=e.CustomerCode and h.PartNo=d.ItemCode  and h.EntryNo=J.EntryNo and d.ItemCode not in (Select PartNo from Tbl_NPDOperationHd G Where g.PartNo=h.PartNo and j.ProcessNo=g.ProcessCode)", "Part", "d.ItemCode", "c.ItemName", this, "where", "Item Code", "Item Name", "Asc", "d.CustomerCode", "Customer Code", "e.CustomerName", "Customer Name", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Process1":
                        //SW.SWComSearch("select distinct a.ProcessNo,a.ProcessDescription from Tbl_NPDProcessFlowChartDt a,Tbl_NPDProcessFlowChartHd b where a.EntryNo=b.EntryNo and b.PartNo='" + (TxtPartNo.Text) + "' and a.ProcessNo not in (select distinct ProcessCode from Tbl_NPDOperationHd where b.PartNo=PartNo)", "Process1", "a.ProcessNo", "a.ProcessDescription", this, "where", "Process No", "Process Description", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        SW.SWComSearch("select distinct OperationCode,OperationName from tbl_Operation where 1=1", "Process1", "OperationCode", "OperationName", this, "where", "Operation Code", "Operation Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        break;
                    case "Machine":
                        SW.SWComSearch("select distinct MachineCode,MachineName from tbl_machinehd where 1=1", "Machine", "MachineCode", "MachineName", this, "where", "Machine Code", "Machine Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Instrument":
                        SW.SWComSearch("select InstrumentCode,InstrumentName from ViewInstrumentVsGauge", "Instrument", "InstrumentCode", "InstrumentName", this, "", "Instrument Code", "Instrument Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Instrument1":
                        SW.SWComSearch("select InstrumentCode,InstrumentName from ViewInstrumentVsGauge", "Instrument1", "InstrumentCode", "InstrumentName", this, "", "Instrument Code", "Instrument Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Entry":
                        string str5 = "select distinct Entryno from Tbl_NPDOperationHd where  EntryDate between convert(datetime, '" + (DTPEFrom.Text) + "',103) and convert(datetime,'" + (DTPETo.Text) + "',103) ";


                        if (TxtEPartNo.Text != "")
                        {
                            str5 = str5 + "and" + " " + "PartNo=" + "'" + TxtEPartNo.Text + "'";
                        }
                        if (TxtELocationCode.Text != "")
                        {
                            str5 = str5 + "and" + " " + "LocationCode=" + "'" + TxtELocationCode.Text + "'";
                        }
                        if (TxtECustCode.Text != "")
                        {
                            str5 = str5 + "and" + " " + "CustomerCode=" + "'" + TxtECustCode.Text + "'";
                        }
                        if (TxtEOperationCode.Text != "")
                        {
                            str5 = str5 + "and" + " " + "ProcessCode=" + "'" + TxtEOperationCode.Text + "'";
                        }

                        SW.SWComSearch(str5, "Entry", "Entryno", "", this, "where", "Entryno", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");




                        //SW.SWComSearch("select distinct Entryno from Tbl_NPDOperationHd ", "Entry", "Entryno", "PartNo", this, "", "Entry No", "Part No", "Asc", "CustomerName", "Customer Name", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    //case "Customer":
                    //    SW.SWComSearch("select distinct CustomerCode,CustomerName from Tbl_Customer ", "Customer", "CustomerCode", "CustomerName", this, "", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //    break;

                    case "Process":
                        string str4 = "select distinct ProcessCode,ProcessName from Tbl_NPDOperationHd where  EntryDate between convert(datetime, '" + (DTPEFrom.Text) + "',103) and convert(datetime,'" + (DTPETo.Text) + "',103) ";


                        if (TxtEPartNo.Text != "")
                        {
                            str4 = str4 + "and" + " " + "PartNo=" + "'" + TxtEPartNo.Text + "'";
                        }
                        if (TxtELocationCode.Text != "")
                        {
                            str4 = str4 + "and" + " " + "LocationCode=" + "'" + TxtELocationCode.Text + "'";
                        }
                        if (TxtECustCode.Text != "")
                        {
                            str4 = str4 + "and" + " " + "CustomerCode=" + "'" + TxtECustCode.Text + "'";
                        }
                        if (TxtEEntryNo.Text != "")
                        {
                            str4 = str4 + "and" + " " + "EntryNo=" + "'" + TxtEEntryNo.Text + "'";
                        }

                        SW.SWComSearch(str4, "Process", "ProcessCode", "ProcessName", this, "where", "ProcessCode", "ProcessName", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");





                        //SW.SWComSearch("select distinct ProcessCode,ProcessName from Tbl_NPDOperationHd ", "Process", "ProcessCode", "ProcessName", this, "", "Process Code", "Process Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "SCustomer":
                        string str3 = "select distinct CustomerCode,CustomerName from Tbl_NPDOperationHd where  EntryDate between convert(datetime, '" + (DTPEFrom.Text) + "',103) and convert(datetime,'" + (DTPETo.Text) + "',103) ";


                        if (TxtEPartNo.Text != "")
                        {
                            str3 = str3 + "and" + " " + "PartNo=" + "'" + TxtEPartNo.Text + "'";
                        }
                        if (TxtELocationCode.Text != "")
                        {
                            str3 = str3 + "and" + " " + "LocationCode=" + "'" + TxtELocationCode.Text + "'";
                        }
                        if (TxtEOperationCode.Text != "")
                        {
                            str3 = str3 + "and" + " " + "ProcessCode=" + "'" + TxtEOperationCode.Text + "'";
                        }
                        if (TxtEEntryNo.Text != "")
                        {
                            str3 = str3 + "and" + " " + "EntryNo=" + "'" + TxtEEntryNo.Text + "'";
                        }

                        SW.SWComSearch(str3, "SCustomer", "CustomerCode", "CustomerName", this, "where", "CustomerCode", "CustomerName", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");





                        SW.SWComSearch("select distinct CustomerCode,CustomerName from Tbl_NPDOperationHd ", "SCustomer", "CustomerCode", "CustomerName", this, "", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "SPart":
                        string str2 = "select distinct PartNo,PartName from Tbl_NPDOperationHd where  EntryDate between convert(datetime, '" + (DTPEFrom.Text) + "',103) and convert(datetime,'" + (DTPETo.Text) + "',103) ";


                        if (TxtECustCode.Text != "")
                        {
                            str2 = str2 + "and" + " " + "CustomerCode=" + "'" + TxtECustCode.Text + "'";
                        }
                        if (TxtELocationCode.Text != "")
                        {
                            str2 = str2 + "and" + " " + "LocationCode=" + "'" + TxtELocationCode.Text + "'";
                        }
                        if (TxtEOperationCode.Text != "")
                        {
                            str2 = str2 + "and" + " " + "ProcessCode=" + "'" + TxtEOperationCode.Text + "'";
                        }
                        if (TxtEEntryNo.Text != "")
                        {
                            str2 = str2 + "and" + " " + "EntryNo=" + "'" + TxtEEntryNo.Text + "'";
                        }

                        SW.SWComSearch(str2, "SPart", "PartNo", "PartName", this, "where", "PartNo", "PartName", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");






                        //SW.SWComSearch("select distinct PartNo,PartName from Tbl_NPDOperationHd ", "SPart", "PartNo", "PartName", this, "", "Part No", "Part Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "SLocation":
                        string str1 = "select distinct LocationCode,Locationname from Tbl_NPDOperationHd where  EntryDate between convert(datetime, '" + (DTPEFrom.Text) + "',103) and convert(datetime,'" + (DTPETo.Text) + "',103) ";


                        if (TxtECustCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "CustomerCode=" + "'" + TxtECustCode.Text + "'";
                        }
                        if (TxtEPartNo.Text != "")
                        {
                            str1 = str1 + "and" + " " + "PartNo=" + "'" + TxtEPartNo.Text + "'";
                        }
                        if (TxtEOperationCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "ProcessCode=" + "'" + TxtEOperationCode.Text + "'";
                        }
                        if (TxtEEntryNo.Text != "")
                        {
                            str1 = str1 + "and" + " " + "EntryNo=" + "'" + TxtEEntryNo.Text + "'";
                        }
                        SW.SWComSearch(str1, "SLocation", "LocationCode", "Locationname", this, "where", "LocationCode", "Locationname", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");




                        //SW.SWComSearch("select distinct LocationCode,LocationName from Tbl_NPDOperationHd ", "SLocation", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;//CheckedBy

                    case "ApprovedBy":
                        SW.SWComSearch("select distinct EmployeeCode,EmployeeName from Tbl_EmployeeMaster ", "ApprovedBy", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "CheckedBy":
                        SW.SWComSearch("select distinct EmployeeCode,EmployeeName from Tbl_EmployeeMaster ", "CheckedBy", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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

                    case "Entry":
                        TxtEEntryNo.Text = FrmView.listvar;
                        break;
                    case "Part":
                        TxtPartNo.Text = FrmView.listvar;
                        TxtPartName.Text = FrmView.ListSubVar;
                        TxtCustCode.Text = FrmView.ListSubVar1;
                        TxtCustName.Text = FrmView.ListSubVar2;
                        break;
                    //case "Customer":
                    //    TxtCustCode.Text = FrmView.listvar;
                    //    TxtCustName.Text = FrmView.ListSubVar;
                    //    break;
                    case "Process1":
                        TxtProcessCode.Text = FrmView.listvar;
                        TxtProcessName.Text = FrmView.ListSubVar;
                        break;
                    case "Machine":
                        TxtMachineCode.Text = FrmView.listvar;
                        TxtMachineName.Text = FrmView.ListSubVar;
                        break;
                    case "SCustomer":
                        TxtECustCode.Text = FrmView.listvar;
                        TxtECustName.Text = FrmView.ListSubVar;
                        break;
                    case "SPart":
                        TxtEPartNo.Text = FrmView.listvar;
                        TxtEPartName.Text = FrmView.ListSubVar;
                        break;
                    case "SLocation":
                        TxtELocationCode.Text = FrmView.listvar;
                        TxtELocationName.Text = FrmView.ListSubVar;
                        break;

                    case "ApprovedBy":
                        TxtValidatedName.Text = FrmView.ListSubVar;
                        break;
                    case "CheckedBy":
                        TxtCheckedName.Text = FrmView.ListSubVar;
                        break;
                    case "Instrument":
                        int selectedRow1 = FGrdPPSCheck.Row;
                        FGrdPPSCheck[selectedRow1, 3] = FrmView.ListSubVar;
                        break;
                    case "Instrument1":
                         int selectedRow = FGrdQCSCheck.Row;
                        FGrdQCSCheck[selectedRow, 3] = FrmView.ListSubVar;
                        break;
                    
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OperationStandard");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustCode_DoubleClick(object sender, EventArgs e)
        {
            //try
            //{
            //    if (BtnSubmit.Text == "&Submit")
            //    {
            //        Callsearch("Customer");
            //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OperationStandard");
            //        FrmV.Show(this);

            //    }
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
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Part");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OperationStandard");
                    FrmV.Show(this);

                }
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
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OperationStandard");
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

        private void TxtCustCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Customer");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OperationStandard");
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

        private void TxtPartNo_KeyPress(object sender, KeyPressEventArgs e)
        {

            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Part");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OperationStandard");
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

        private void FGrdWrkProcedure_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (FGrdWrkProcedure.Rows.Count > 1)
                {
                    SW.C1RowDelete(FGrdWrkProcedure);
                    SW.SWRowHeaderNocomp(FGrdWrkProcedure);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(FGrdWrkProcedure);
                SW.SWRowHeaderNocomp(FGrdWrkProcedure);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FGrdWrkProcedure, FGrdWrkProcedure.Cols.Count, 13);
                SW.SWRowHeaderNocomp(FGrdWrkProcedure);
            }
        }

        private void FGrdPPSCheck_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F1)
            {
                if (FGrdQCSCheck.ColSel == 3)
                {
                    Callsearch("Instrument");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OperationStandard");
                    FrmV.Show(this);
                }

            }
            if (e.KeyCode == Keys.F2)
            {
                if (FGrdPPSCheck.Rows.Count > 1)
                {
                    SW.C1RowDelete(FGrdPPSCheck);
                    SW.SWRowHeaderNocomp(FGrdPPSCheck);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(FGrdPPSCheck);
                SW.SWRowHeaderNocomp(FGrdPPSCheck);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FGrdPPSCheck, FGrdPPSCheck.Cols.Count, 13);
                SW.SWRowHeaderNocomp(FGrdPPSCheck);
            }
        }

        private void FGrdTCFrequency_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (FGrdTCFrequency.Rows.Count > 1)
                {
                    SW.C1RowDelete(FGrdTCFrequency);
                    SW.SWRowHeaderNocomp(FGrdTCFrequency);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(FGrdTCFrequency);
                SW.SWRowHeaderNocomp(FGrdTCFrequency);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FGrdTCFrequency, FGrdTCFrequency.Cols.Count, 13);
                SW.SWRowHeaderNocomp(FGrdTCFrequency);
            }
        }

        private void FGrdQCSCheck_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F1)
            {
                if (FGrdQCSCheck.ColSel == 3)
                {
                    Callsearch("Instrument1");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OperationStandard");
                    FrmV.Show(this);
                }

            }
            if (e.KeyCode == Keys.F2)
            {
                if (FGrdQCSCheck.Rows.Count > 1)
                {
                    SW.C1RowDelete(FGrdQCSCheck);
                    SW.SWRowHeaderNocomp(FGrdQCSCheck);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(FGrdQCSCheck);
                SW.SWRowHeaderNocomp(FGrdQCSCheck);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FGrdQCSCheck, FGrdQCSCheck.Cols.Count, 13);
                SW.SWRowHeaderNocomp(FGrdQCSCheck);
            }
        }

        private void FlexEditPLCP_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                if (FlexEditPLCP.MouseRow >0)
                {
                    int CurrentRow = FlexEditPLCP.Row;
                    if (CurrentRow >= 1)
                    {
                        if (Convert.ToString(FlexEditPLCP[CurrentRow, 1]) != "" || Convert.ToString(FlexEditPLCP[CurrentRow, 1]) != null)
                        {
                            if (FlexEditPLCP.ColSel == 5)
                            {
                                SW.SetFunctionalrights("Marketing", "Customer Schedule");
                                //  MonthlySchedule_Activated("", e);
                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                string sp = Convert.ToString(FlexEditPLCP[CurrentRow, 1]);
                                string[] sps;
                                sps = sp.Split("/".ToCharArray());
                                TxtEntryNo.Text = Convert.ToString(FlexEditPLCP[CurrentRow, 1]).Substring(sps[0].Length - 5, 5);
                                //TxtSchAcc.Text = sps[1];
                                DisplayHeaderTable(sp);
                                DisplayDtTable(sp);
                                DisplayDtTable1(sp);
                                DisplayDtTable2(sp);
                                DisplayDtTable3(sp);
                                tabControl1.SelectedTab = Add;
                                TxtPreparedName.Text = MdlAuto.StrUserName;

                                SW.SWFormButtonStatus(this, "Update");
                                FlexEditPLCP.Col = 1;
                            }
                            else if (FlexEditPLCP.ColSel == 6)
                            {

                                StrAction = "Delete";
                                FlexEditPLCP.Col = 1;
                                string SchNo = Convert.ToString(FlexEditPLCP[CurrentRow, 1]);
                                //string TblSchNo = SW.SWGet_Name("MonthSchNo", "Tbl_SchMonthHd", "MonthSchNo", SchNo);
                                //if (SchNo == TblSchNo)
                                //{
                                //if (SW.ChkReverseData("This Schedule No", "Tbl_SchAmdHd", "MonthSchNo", Convert.ToString(FlexEditPLCP[CurrentRow, 1]), "", "", "Schedule Amendment"))
                                //{
                                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        String StrDeleteErrorResult;
                                        DataTable DeleteDtData = new DataTable();
                                        DeleteDtData = BL.DeleteNPDOperation(Convert.ToString(FlexEditPLCP[CurrentRow, 1]), "Delete","","","","","","");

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
                                            FlexEditPLCP.Rows.Count = 1;
                                            SW.SWCntrlsClear(this);
                                            StrAction = "Save";
                                            SW.SWFormButtonStatus(this, "Save");
                                            FlexEditPLCP.Rows.Count = 2;
                                            int Row = FlexEditPLCP.Row;
                                            TxtPreparedName.Text = MdlAuto.StrUserName;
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    FGrdWrkProcedure.Rows.Count = 1;
                    FGrdPPSCheck.Rows.Count = 1;
                    FGrdTCFrequency.Rows.Count = 1;
                    FGrdQCSCheck.Rows.Count = 1;
                    pictureBox1.ImageLocation = null;
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    //AutoGen();
                    TxtLocationCode.Focus();
                    FillGrid();
                    TxtPreparedName.Text = MdlAuto.StrUserName;
                    pictureBox1.Image = null;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                //BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {

            FlexEditPLCP.Rows.Count = 1;

            DataSet DS = new DataSet();
            DS = BL.selectNPDOperation("Get", TxtEEntryNo.Text, TxtELocationCode.Text, TxtECustCode.Text, TxtEPartNo.Text, TxtEOperationCode.Text, DTPEFrom.Text, DTPETo.Text);
           
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    FlexEditPLCP.Rows.Add();
                    // FlexAppotEdit[i + 1, 0] = DS.Rows[i]["RowNumber"].ToString();

                    FlexEditPLCP[i + 1, 1] = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                    FlexEditPLCP[i + 1, 2] = Convert.ToDateTime(DS.Tables[0].Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");


                    FlexEditPLCP[i + 1, 3] = DS.Tables[0].Rows[i]["CustomerCode"].ToString();
                    FlexEditPLCP[i + 1, 4] = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", DS.Tables[0].Rows[i]["CustomerCode"].ToString());
                }
                SW.SWRowHeaderNocomp(FlexEditPLCP);
            }
            SW.SWRowHeaderNocomp(FlexEditPLCP);
        }
        string photo;
        private void BtnUpload_Click(object sender, EventArgs e)
        {
            try
            {
                OpenFileDialog.Title = "Select a File";
                OpenFileDialog.Filter = "Image File|*.jpg||*.gif||*.bmp";
                OpenFileDialog.FileName = "";
                if (OpenFileDialog.ShowDialog() != DialogResult.Cancel)
                {
                    string photo;
                    photo = OpenFileDialog.FileName; ;
                    if (photo != "")
                    {
                        pictureBox1.ImageLocation = photo.ToString();
                        pictureBox1.SizeMode = PictureBoxSizeMode.StretchImage;
                        string filename = photo;
                        byte[] imageByte = System.IO.File.ReadAllBytes(filename);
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
        public void ImagesToDataTable()
        {

            String imgepath = "";
            if (pictureBox1.ImageLocation != null && pictureBox1.ImageLocation != "")
            {
                imgepath = pictureBox1.ImageLocation.ToString();
            }
            if (pictureBox1.ImageLocation != null && pictureBox1.ImageLocation != "")
            {
                if (StrAction != "DELETE")
                {
                    Blayer BL = new Blayer();
                    System.Data.DataSet DtAllocate = new System.Data.DataSet();
                    System.IO.FileInfo VarFile = new System.IO.FileInfo(imgepath);
                    string StrFolderPath = Path.GetDirectoryName(Application.ExecutablePath) + "\\Photos\\";
                    string StrFileName = TxtLocationCode.Text + DateTime.Now.ToString("ddMMyyyyhhmmss") + ".jpg";
                    File.Copy(imgepath, StrFolderPath + StrFileName);
                    FilePath = StrFolderPath + StrFileName;
                }
            }
        }

        private void BtnPreview_Click(object sender, EventArgs e)
        {
            try
            {
                pictureBox1.Image = null;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtELocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("SLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OperationStandard");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtECustCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("SCustomer");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OperationStandard");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEPartNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("SPart");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OperationStandard");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEOperationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Process");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OperationStandard");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEEntryNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Entry");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OperationStandard");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtELocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OperationStandard");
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

        private void TxtECustCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SCustomer");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OperationStandard");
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

        private void TxtEPartNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SPart");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OperationStandard");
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

        private void TxtEOperationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Process");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OperationStandard");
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

        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (tabControl1.SelectedTab.Text == "Edit")
                {
                    SW.SWCntrlsClear(this);
                    FGrdPPSCheck.Rows.Count = 1;
                    FGrdTCFrequency.Rows.Count = 1;
                    FGrdQCSCheck.Rows.Count = 1;
                    FGrdWrkProcedure.Rows.Count = 1;

                    CodeGen();
                    StrAction = "Save";
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    TxtPreparedName.Text = MdlAuto.StrUserName;
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        SW.SWCntrlsClear(this);
                        FGrdPPSCheck.Rows.Count = 1;
                        FGrdTCFrequency.Rows.Count = 1;
                        FGrdQCSCheck.Rows.Count = 1;
                        FGrdWrkProcedure.Rows.Count = 1;
                        CodeGen();
                        ///AutoGen();
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        TxtPreparedName.Text = MdlAuto.StrUserName;
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
            SW.SWRowHeaderNoComp(FlexEditPLCP);
        }

        private void TxtProcessCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Process1");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OperationStandard");
                    FrmV.Show(this);
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtProcessCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    TxtLocationCode.ReadOnly = true;
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Process1");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OperationStandard");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

           
        }

        private void TxtProcessCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Process1");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OperationStandard");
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

        private void TxtMachineCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Machine");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OperationStandard");
                    FrmV.Show(this);
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMachineCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            //    {
            //        Callsearch("Machine");
            //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OperationStandard");
            //        FrmV.ShowDialog(this);
            //        e.Handled = true;
            //    }
            //    e.Handled = true;
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtMachineCode_KeyDown(object sender, KeyEventArgs e)
        {
            //try
            //{
            //    int keyCode = (int)Keys.F1;
            //    if ((int)e.KeyCode == keyCode)
            //    {
            //        TxtLocationCode.ReadOnly = true;
            //        if (BtnSubmit.Text == "&Submit")
            //        {
            //            Callsearch("Machine");
            //            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OperationStandard");
            //            FrmV.Show(this);
            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void button1_Click(object sender, EventArgs e)
        {
            TxtELocationCode.Clear();
            TxtELocationName.Clear();
            TxtEPartNo.Clear();
            TxtEPartName.Clear();
            TxtECustCode.Clear();
            TxtECustName.Clear();
            TxtEEntryNo.Clear();
            TxtEOperationCode.Clear();
            TxtEOperationName.Clear();
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OperationStandard");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    TxtLocationCode.ReadOnly = true;
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Customer");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OperationStandard");
                        FrmV.Show(this);
                    }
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
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    TxtLocationCode.ReadOnly = true;
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Part");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OperationStandard");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtELocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    TxtLocationCode.ReadOnly = true;
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("SLocation");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OperationStandard");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtECustCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    TxtLocationCode.ReadOnly = true;
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("SCustomer");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OperationStandard");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEPartNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    TxtLocationCode.ReadOnly = true;
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("SPart");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OperationStandard");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEOperationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    TxtLocationCode.ReadOnly = true;
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Process");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OperationStandard");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEEntryNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    TxtLocationCode.ReadOnly = true;
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Entry");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OperationStandard");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtValidatedName_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("ApprovedBy");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OperationStandard");
                FrmV.Show(this);


            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtValidatedName_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("ApprovedBy");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OperationStandard");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void chkRev_CheckedChanged(object sender, EventArgs e)
        {

           
        }

        private void chkRev_CheckedChanged_1(object sender, EventArgs e)
        {
            if (chkRev.Checked == true)
            {
                groupBox2.Visible = true;
                LblRev.Visible = true;
                LblRevDate.Visible = true;
                LblRevision.Visible = true;
                TxtRevNo.Visible = true;
                TxtRevDt.Visible = true;
                TxtDescription3.Visible = true;
                TxtPreparedName.Text = MdlAuto.StrUserName;

                int count = 0;
                SqlConnection con;
                con = SW.SwotConnection();
                con.Open();
                DataSet DS = new DataSet();
                SqlDataAdapter SDA = new SqlDataAdapter("select MAX(CONVERT(numeric(18,0),RevisionNo)) as 'Revision' from Tbl_NPDOperationHd where EntryNo='" + TxtLocationCode.Text + TxtEntryNo.Text + '/' + TxtAccYear.Text + "'", con);
                SDA.Fill(DS, "Tbl_NPDOperationHd");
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
                        TxtDescription3.Clear();
                    }
                }
                TxtRevNo.Text = count.ToString();
                con.Close();
            }
            else
            {
                groupBox2.Visible = false;
                LblRev.Visible = false;
                LblRevDate.Visible = false;
                LblRevision.Visible = false;
                TxtRevNo.Visible = false;
                TxtRevDt.Visible = false;
                TxtDescription3.Visible = false;
                chkRev.Visible = false;
                TxtPreparedName.Text = MdlAuto.StrUserName;

                SqlConnection con;
                con = SW.SwotConnection();
                con.Open();
                DataSet DS = new DataSet();
                SqlDataAdapter SDA = new SqlDataAdapter("select MAX(CONVERT(numeric(18,0),RevisionNo)) as 'Revision' from Tbl_NPDOperationHd where EntryNo='" + TxtEntryNo.Text + "'", con);
                SDA.Fill(DS, "Tbl_NPDProcessFlowChartHd");
                int row = DS.Tables[0].Rows.Count;
                for (int i = 0; i < row; i++)
                {
                    if (DS.Tables[0].Rows[i]["Revision"] != DBNull.Value)
                    {
                        TxtRevNo.Text = DS.Tables[0].Rows[i]["Revision"].ToString();
                    }
                    else
                    {
                        TxtRevNo.Text = "";
                    }
                }
                TxtRevNo.Text = "";
                con.Close();
            }
        }

        private void FGrdPPSCheck_DoubleClick(object sender, EventArgs e)
        {
            int selectedRow = FGrdPPSCheck.Row;

            if (FGrdPPSCheck.ColSel == 3)
            {
                Callsearch("Instrument");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OperationStandard");
                FrmV.Show(this);
            }
        }

        private void FGrdQCSCheck_DoubleClick(object sender, EventArgs e)
        {
            int selectedRow = FGrdQCSCheck.Row;

            if (FGrdQCSCheck.ColSel == 3)
            {
                Callsearch("Instrument1");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OperationStandard");
                FrmV.Show(this);
            }
        }

        private void TxtCheckedName_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("CheckedBy");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OperationStandard");
                FrmV.Show(this);


            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCheckedName_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("CheckedBy");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OperationStandard");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

            

    }
}
