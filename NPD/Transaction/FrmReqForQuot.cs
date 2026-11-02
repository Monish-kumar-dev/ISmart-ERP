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

namespace SWOT_MFG
{
    public partial class FrmReqForQuot : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult, StrTmpInc, ErrorResult;
        int IncNo;
        int _intIncNo;
        string FileExtension = "";
        String UplodeFile = "";
        int CNC1, CNC2, CNC3, VMC1, VMC2 = 0;
        String Approve = "";
        string ReqNoChk = "";

        public FrmReqForQuot(String ReqNo = "")
        {
            if (!String.IsNullOrEmpty(ReqNo))
            {
                Approve = "1";
                InitializeComponent();
                BtnSubmit.Text = "&Approve";
                StrAction = "Approve";
                ReqNoChk = ReqNo;
                DisplayHeaderTable(ReqNo, "SelectHD");
                string EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                string EmployeeName = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", EmployeeCode);
                CmbStatus.Visible = true;
                label12.Visible = true;
                
            }
        }

        public FrmReqForQuot()
        {
            InitializeComponent();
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

        private void label13_Click(object sender, EventArgs e)
        {

        }

        private void textBox17_TextChanged(object sender, EventArgs e)
        {

        }
        public void Callsearch(string _strOpt)
        {

            switch (_strOpt)
            {
                case "Location":
                    SW.SWComSearch("select LocationCode,LocationName from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "ItemCode":
                    SW.SWComSearch("select distinct ItemCode,ItemName from tbl_Itemhd", "ItemCode", "ItemCode", "ItemName", this, "", "Item Code", "Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "ReqEmp":
                    SW.SWComSearch("select distinct EmployeeCode,EmployeeName from Tbl_EmployeeMaster", "ReqEmp", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "ReqNo":
                    SW.SWComSearch("select ReqNo,ReqDate,PartNo from Tbl_RFQHD", "ReqNo", "ReqNo", "ReqDate", this, "", "Request No", "Request Date", "Asc", "PartNo", "Part No", "", "", "", "", "", "", "", "", "", 0, "");
                    break;


            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "Location":
                        TxtLocCode.Text = FrmView.listvar;
                        TxtLocName.Text = FrmView.ListSubVar;
                        CodeGen();
                        break;

                    case "ItemCode":
                        TxtPartNo.Text = FrmView.listvar;
                        TxtPartName.Text = FrmView.ListSubVar;
                        TxtRate.Text = SW.SWGet_Name("Cost", "Tbl_Itemhd", "ItemCode", TxtPartNo.Text);
                        TxtCuttingCost.Text = SW.SWGet_Name("Rate", "Tbl_Operation", "OperationName", "CUTTING");
                        TxtCNC1Mhr.Text = SW.SWGet_Name("MachineCost", "Tbl_MachineHd", "MachineCode", "C001");
                        TxtCNC2Mhr.Text = SW.SWGet_Name("MachineCost", "Tbl_MachineHd", "MachineCode", "C002");
                        TxtCNC3Mhr.Text = SW.SWGet_Name("MachineCost", "Tbl_MachineHd", "MachineCode", "C003");
                        TxtMhrVMC1.Text = SW.SWGet_Name("MachineCost", "Tbl_MachineHd", "MachineCode", "C001");
                        TxtMhrVMC2.Text = SW.SWGet_Name("MachineCost", "Tbl_MachineHd", "MachineCode", "C002");
                        TxtEnc.Text = SW.SWGet_Name("Rate", "Tbl_Operation", "OperationName", "ENC");
                        TxtHardFc.Text = SW.SWGet_Name("Rate", "Tbl_Operation", "OperationName", "Hard face");
                        TxtCrPlat.Text = SW.SWGet_Name("Rate", "Tbl_Operation", "OperationName", "CR Platting");
                        break;

                    case "ReqEmp":
                        TxtRfqSender.Text = FrmView.listvar;
                        break;

                    case "ReqNo":
                        TxtSReqNo.Text = FrmView.listvar;
                        FillGrid("Get");
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ReqForQuot");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        FrmView fv = new FrmView(this, "ReqForQuot");
                        fv.Show(this);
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

        private void TxtLocCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    FrmView fv = new FrmView(this, "ReqForQuot");
                    fv.Show(this);
                }
                e.Handled = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ItemCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ReqForQuot");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtRfqSender_DoubleClick(object sender, EventArgs e)
        {
            /*try
            {
                Callsearch("ReqEmp");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ReqForQuot");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }*/
        }

        private void TxtRfqSender_KeyDown(object sender, KeyEventArgs e)
        {
            /* try
             {
                 if (e.KeyCode != Keys.Escape)
                 {
                     int keyCode = (int)Keys.F1;
                     if ((int)e.KeyCode == keyCode)
                     {
                         Callsearch("ReqEmp");
                         FrmView fv = new FrmView(this, "ReqForQuot");
                         fv.Show(this);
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
             }*/
        }

        private void TxtPartNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ItemCode");
                        FrmView fv = new FrmView(this, "ReqForQuot");
                        fv.Show(this);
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

        private void TxtPartNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ItemCode");
                    FrmView fv = new FrmView(this, "ReqForQuot");
                    fv.Show(this);
                }
                e.Handled = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtRfqSender_KeyPress(object sender, KeyPressEventArgs e)
        {
            /* try
             {
                 if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                 {
                     Callsearch("ReqEmp");
                     FrmView fv = new FrmView(this, "ReqForQuot");
                     fv.Show(this);
                 }
                 e.Handled = false;
             }
             catch (Exception ex)
             {
                 MessageBox.Show(ex.Message.ToString());
             }*/
        }

        private void CodeGen()
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    _intIncNo = SW.SWGetMaxCode("Tbl_RFQHD", "IncNo", "LocCode", "AccYr", SWOT_MFG.MdlAuto.StrAccYear, TxtLocCode.Text);
                    TxtReqNo.Text = "RFQ" + Convert.ToString(String.Format("{0:D5}", _intIncNo));
                    TxtReqDt.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                    TxtAccYr.Text = MdlAuto.StrAccYear;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmReqForQuot_Load(object sender, EventArgs e)
        {
            try
            {
                if (Approve != "1")
                {
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    BtnSubmit.Text = "&Submit";
                   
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
                if (BtnSubmit.Text != "&Approve")
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        StrAction = "Save";
                    }
                    else
                    {
                        StrAction = "Update";
                    }
                    if (SW.ValidateForm(this) == true)
                    {
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                        }
                    }
                }
                else
                {
                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        RFQApprove();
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
                String Type = "";
                if (StrAction == "Save")
                {
                    Type = "Insert";
                    InsertTable(Type);
                }
                else if (StrAction == "Update")
                {
                    Type = "Update";
                    InsertTable(Type);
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

            String Com = TxtLocCode.Text + "/" + TxtReqNo.Text + "/" + TxtAccYr.Text;

            if (ChkCnc1.Checked == false)
            {
                TxtCNC1Stime.Text = "0.00";
                TxtCNC1Mhr.Text = "0.00";
                TxtCNC1StCost.Text = "0.00";
                TxtCNC1CyTime.Text = "0.00";
                TxtCncMch1Cost.Text = "0.00";
            }
            if (ChkCnc2.Checked == false)
            {
                TxtCNC2Stime.Text = "0.00";
                TxtCNC2Mhr.Text = "0.00";
                TxtCNC2StCost.Text = "0.00";
                TxtCNC2CyTime.Text = "0.00";
                TxtCncMch2Cost.Text = "0.00";
            }
            if (ChkCnc3.Checked == false)
            {
                TxtCNC3Stime.Text = "0.00";
                TxtCNC3Mhr.Text = "0.00";
                TxtCNC3StCost.Text = "0.00";
                TxtCNC3CyTime.Text = "0.00";
                TxtCncMch3Cost.Text = "0.00";
            }
            if (ChkVmc1.Checked == false)
            {
                TxtSetTimeVMC1.Text = "0.00";
                TxtMhrVMC1.Text = "0.00";
                TxtStCostVMC1.Text = "0.00";
                TxtCyTimeVMC1.Text = "0.00";
                TxtMacCostVMC1.Text = "0.00";
            }
            if (ChkVmc2.Checked == false)
            {
                TxtSetTimeVMC2.Text = "0.00";
                TxtMhrVMC2.Text = "0.00";
                TxtStCostVMC2.Text = "0.00";
                TxtCyTimeVMC2.Text = "0.00";
                TxtMacCostVMC2.Text = "0.00";
            }


            if (ChkCnc1.Checked == true)
            {
                CNC1 = 1;
            }
            if (ChkCnc2.Checked == true)
            {
                CNC2 = 1;
            }
            if (ChkCnc3.Checked == true)
            {
                CNC3 = 1;
            }
            if (ChkVmc1.Checked == true)
            {
                VMC1 = 1;
            }
            if (ChkVmc2.Checked == true)
            {
                VMC2 = 1;
            }

            DataTable dt = new DataTable();

            dt = BL.SelectReqQuot(TxtLocCode.Text, Com.ToString(), TxtAccYr.Text, TxtReqDt.Text, TxtPartNo.Text, CmbFesi.Text, TxtReason.Text, TxtRfqDt.Text, TxtRfqRecDt.Text, TxtRfqSender.Text, TxtMailId.Text,
                TxtQty.Text, TxtInputOd.Text, TxtInputId.Text, TxtInputLen.Text, TxtRmWt.Text, TxtLossFact.Text, TxtRmInput.Text, TxtRate.Text, TxtRmCost.Text, TxtCuttingCost.Text, TxtPreMCost.Text,
                CNC1, TxtCNC1Stime.Text, TxtCNC1Mhr.Text, TxtCNC1StCost.Text, TxtCNC1CyTime.Text, TxtCncMch1Cost.Text, CNC2, TxtCNC2Stime.Text, TxtCNC2Mhr.Text, TxtCNC2StCost.Text, TxtCNC2CyTime.Text,
                TxtCncMch2Cost.Text, CNC3, TxtCNC3Stime.Text, TxtCNC3Mhr.Text, TxtCNC3StCost.Text, TxtCNC3CyTime.Text, TxtCncMch3Cost.Text, VMC1, TxtSetTimeVMC1.Text, TxtMhrVMC1.Text, TxtStCostVMC1.Text, TxtCyTimeVMC1.Text,
                TxtMacCostVMC1.Text, VMC2, TxtSetTimeVMC2.Text, TxtMhrVMC2.Text, TxtStCostVMC2.Text, TxtCyTimeVMC2.Text, TxtMacCostVMC2.Text, TxtBur.Text, TxtEnc.Text, TxtHardFc.Text, TxtCrPlat.Text,
                TxtNdt.Text, TxtHeatTrt.Text, TxtPmiCost.Text, TxtProcessCst.Text, TxtMfgCost.Text, TxtPackCost.Text, TxtTrnsPrtCost.Text, TxtProfit.Text, TxtInr.Text, TxtUsd.Text, TxtEstCost.Text,
                TxtLeadTime.Text, TxtPckPer.Text, TxtTransPer.Text, MdlAuto.StrUserName, Type, _intIncNo, TxtDrwNo.Text, TxtDocNo.Text);

            ErrorResult = BL.checkErrorinDatatable(dt);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show(dt.Rows[0][0].ToString(), SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                SW.SWCntrlsClear(this);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                CodeGen();
                label1.Visible = false;
                TxtReason.Visible = false;
                TxtRmInput.Clear();
                TxtRmCost.Clear();
                TxtProcessCst.Clear();
                TxtMfgCost.Clear();
                TxtPackCost.Clear();
                TxtTrnsPrtCost.Clear();
                TxtProfit.Clear();
                TxtInr.Clear();
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void BtnBrws_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtPartNo.Text) != "")
            {
                DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
                if (result == DialogResult.OK) // Test result.
                {
                    string file = openFileDialog1.FileName;
                    String filename = DialogResult.ToString();
                    TxtDrwNo.Text = file;
                    FileExtension = Path.GetExtension(Convert.ToString(TxtDrwNo.Text));
                }
            }
        }

        private void BtnPreview_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtPartNo.Text) != "")
            {
                if (Convert.ToString(TxtDrwNo.Text) != "")
                {
                    System.Diagnostics.Process.Start(Convert.ToString(TxtDrwNo.Text));
                }
            }
        }

        private void BtnUpload_Click(object sender, EventArgs e)
        {
            if (TxtDrwNo.Text != "")
            {
                String Path = Convert.ToString(TxtDrwNo.Text);
                string item = Convert.ToString(TxtPartNo.Text);
                FileCopy2(Path, item);
                TxtDrwNo.Text = Convert.ToString(UplodeFile);
                MessageBox.Show("File Uploaded Successfully", SW.strCompanyName);
            }
        }

        private void FileCopy2(string filepath, string Item)
        {
            try
            {
                if (Convert.ToString(filepath) != "")
                {
                    string com = TxtPartNo.Text;
                    string sp = filepath;
                    string[] sps;
                    sps = sp.Split(".".ToCharArray());

                    string fileName = com;

                    string sourcePath = filepath;
                    string targetPath = System.IO.Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().Location) + "\\FlowProcessDrawingNo";

                    string sourceFile = System.IO.Path.Combine(sourcePath);
                    UplodeFile = System.IO.Path.Combine(sourcePath);
                    string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                    if (!System.IO.Directory.Exists(targetPath))
                    {
                        System.IO.Directory.CreateDirectory(targetPath);
                    }
                    UplodeFile = destFile;

                    string ExsitFile = System.IO.Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().Location) + "\\FlowProcessDrawingNo\\" + fileName + "." + sps.Last();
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
            }
            catch (System.IO.IOException e)
            {
                Console.WriteLine(e.Message);
                return;
            }
        }

        private void BtnBrws2_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtPartNo.Text) != "")
            {
                DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
                if (result == DialogResult.OK) // Test result.
                {
                    string file = openFileDialog1.FileName;
                    String filename = DialogResult.ToString();
                    TxtDocNo.Text = file;
                    FileExtension = Path.GetExtension(Convert.ToString(TxtDocNo.Text));
                }
            }
        }

        private void BtnPreview2_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtPartNo.Text) != "")
            {
                if (Convert.ToString(TxtDocNo.Text) != "")
                {
                    System.Diagnostics.Process.Start(Convert.ToString(TxtDocNo.Text));
                }
            }
        }

        private void TxtQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtQty.Text), e);
        }

        private void TxtRmWt_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtRmWt.Text), e);
        }

        private void TxtRmInput_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtRmInput.Text), e);
        }

        private void TxtRate_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtRate.Text), e);
        }

        private void TxtCuttingCost_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtCuttingCost.Text), e);
        }

        private void TxtPreMCost_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtPreMCost.Text), e);
        }

        private void TxtCncMch1Cost_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtCncMch1Cost.Text), e);
        }

        private void TxtCNC1StCost_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtCNC1StCost.Text), e);
        }

        private void BtnUpload1_Click(object sender, EventArgs e)
        {
            if (TxtDrwNo.Text != "")
            {
                String Path = Convert.ToString(TxtDrwNo.Text);
                string item = Convert.ToString(TxtPartNo.Text);
                FileCopy2(Path, item);
                TxtDrwNo.Text = Convert.ToString(UplodeFile);
                MessageBox.Show("File Uploaded Successfully", SW.strCompanyName);
            }
        }

        private void CmbFesi_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbFesi.Text == "Yes")
            {
                label1.Visible = true;
                TxtReason.Visible = true;
            }
            else
            {
                label1.Visible = false;
                TxtReason.Visible = false;
            }
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtRfqDt.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtRfqRecDt.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInputLen_TextChanged(object sender, EventArgs e)
        {
            RmWtCalculation();
        }

        private void TxtInputLen_Leave(object sender, EventArgs e)
        {
            RmWtCalculation();
        }

        private void RmWtCalculation()
        {
            try
            {
                if (TxtInputOd.Text == "") TxtInputOd.Text = "0.00";
                if (TxtInputId.Text == "") TxtInputId.Text = "0.00";
                if (TxtInputLen.Text == "") TxtInputLen.Text = "0.00";
                Double RmWt1 = 0;
                RmWt1 = (7.85) * (((Convert.ToDouble(TxtInputOd.Text) * Convert.ToDouble(TxtInputOd.Text)) - (Convert.ToDouble(TxtInputId.Text) * Convert.ToDouble(TxtInputId.Text))) * (Convert.ToDouble(TxtInputLen.Text)) * 8 / 1000000);
                TxtRmWt.Text = Convert.ToString(RmWt1);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void RmInputWtKg()
        {
            try
            {
                if (TxtRmWt.Text == "") TxtRmWt.Text = "0.00";
                if (TxtLossFact.Text == "") TxtLossFact.Text = "0.00";
                Double RmInput = 0;
                RmInput = Convert.ToDouble(TxtRmWt.Text) * (Convert.ToDouble(TxtLossFact.Text) + 100);
                TxtRmInput.Text = Convert.ToString(RmInput);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void RmCost()
        {
            try
            {
                //(Rate*Input weight)+(Inut weight*5)

                if (TxtRmWt.Text == "") TxtInputOd.Text = "0.00";
                if (TxtInputId.Text == "") TxtInputId.Text = "0.00";
                if (TxtRate.Text == "") TxtRate.Text = "0.00";
                if (TxtRmInput.Text == "") TxtRmInput.Text = "0.00";
                Double RmCost = 0;
                RmCost = (Convert.ToDouble(TxtRate.Text) * Convert.ToDouble(TxtRmInput.Text)) + (Convert.ToDouble(TxtRmInput.Text) * 5);
                TxtRmCost.Text = Convert.ToString(RmCost);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLossFact_TextChanged(object sender, EventArgs e)
        {
            RmInputWtKg();
        }

        private void TxtLossFact_Leave(object sender, EventArgs e)
        {
            RmInputWtKg();
        }

        private void TxtRate_TextChanged(object sender, EventArgs e)
        {
            RmCost();
        }

        private void TxtRate_Validated(object sender, EventArgs e)
        {
            RmCost();
        }

        private void settingcost()
        {

        }

        private void TxtCNC1Stime_Enter(object sender, EventArgs e)
        {
            if (TxtCNC1Stime.Text == "HH:MM:SS")
            {
                TxtCNC1Stime.Text = "";
                TxtCNC1Stime.ForeColor = Color.Gray;
            }
        }

        private void TxtCNC1Stime_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWTime(keyascii, TxtCNC1Stime);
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

        private void TxtCNC1Stime_Leave(object sender, EventArgs e)
        {
           
        }

        private void TxtCNC2Stime_Enter(object sender, EventArgs e)
        {
            
        }

        private void TxtCNC2Stime_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWTime(keyascii, TxtCNC2Stime);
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

        private void TxtCNC2Stime_Leave(object sender, EventArgs e)
        {
            if (TxtCNC2Stime.Text.Length == 0)
            {
                TxtCNC2Stime.Text = "HH:MM:SS";
                TxtCNC2Stime.ForeColor = Color.Gray;
            }
        }

        private void TxtCNC3Stime_Enter(object sender, EventArgs e)
        {
            if (TxtCNC3Stime.Text == "HH:MM:SS")
            {
                TxtCNC3Stime.Text = "";
                TxtCNC3Stime.ForeColor = Color.Gray;
            }
        }

        private void TxtCNC3Stime_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWTime(keyascii, TxtCNC3Stime);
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

        private void TxtCNC3Stime_Leave(object sender, EventArgs e)
        {
            if (TxtCNC3Stime.Text.Length == 0)
            {
                TxtCNC3Stime.Text = "HH:MM:SS";
                TxtCNC3Stime.ForeColor = Color.Gray;
            }
        }

        private void TxtCNC1StCost_Click(object sender, EventArgs e)
        {
            try
            {
                SettingCost();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void SettingCost()
        {
            try
            {
                Double MatCost1, MatCost2, MatCost3 = 0;
                if (TxtCNC1Stime.Text == "") TxtCNC1Stime.Text = "0.00";
                if (TxtCNC2Stime.Text == "") TxtCNC2Stime.Text = "0.00";
                if (TxtCNC3Stime.Text == "") TxtCNC3Stime.Text = "0.00";
                if (TxtCNC1Mhr.Text == "") TxtCNC1Mhr.Text = "0.00";
                if (TxtCNC2Mhr.Text == "") TxtCNC2Mhr.Text = "0.00";
                if (TxtCNC3Mhr.Text == "") TxtCNC3Mhr.Text = "0.00";
                if (TxtQty.Text == "") TxtQty.Text = "0.00";
                String Time1 = TxtCNC1Stime.Text.Replace(":", ".");
                String Time2 = TxtCNC2Stime.Text.Replace(":", ".");
                String Time3 = TxtCNC3Stime.Text.Replace(":", ".");
                TxtCNC2Stime.Text.Replace(":", ".");
                TxtCNC3Stime.Text.Replace(":", ".");
                MatCost1 = (Convert.ToDouble(Time1) * Convert.ToDouble(TxtCNC1Mhr.Text)) / Convert.ToDouble(TxtQty.Text);
                TxtCNC1StCost.Text = MatCost1.ToString();
                MatCost2 = (Convert.ToDouble(Time2) * Convert.ToDouble(TxtCNC2Mhr.Text)) / Convert.ToDouble(TxtQty.Text);
                TxtCNC2StCost.Text = MatCost2.ToString();
                MatCost3 = (Convert.ToDouble(Time3) * Convert.ToDouble(TxtCNC3Mhr.Text)) / Convert.ToDouble(TxtQty.Text);
                TxtCNC3StCost.Text = MatCost3.ToString();

                if (TxtCNC1StCost.Text == "NaN")
                {
                    TxtCNC1StCost.Text = "0.00";
                }
                if (TxtCNC2StCost.Text == "NaN")
                {
                    TxtCNC2StCost.Text = "0.00";
                }
                if (TxtCNC3StCost.Text == "NaN")
                {
                    TxtCNC3StCost.Text = "0.00";
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void SettingCostVMC()
        {
            try
            {
                Double Mat2Cost1, Mat2Cost2 = 0;
                if (TxtStCostVMC1.Text == "") TxtStCostVMC1.Text = "0.00";
                if (TxtStCostVMC2.Text == "") TxtStCostVMC2.Text = "0.00";
                if (TxtSetTimeVMC1.Text == "") TxtSetTimeVMC1.Text = "0.00";
                if (TxtSetTimeVMC2.Text == "") TxtSetTimeVMC2.Text = "0.00";
                if (TxtMhrVMC1.Text == "") TxtMhrVMC1.Text = "0.00";
                if (TxtMhrVMC2.Text == "") TxtMhrVMC2.Text = "0.00";
                if (TxtQty.Text == "") TxtQty.Text = "0.00";
                String Time1 = TxtSetTimeVMC1.Text.Replace(":", ".");
                String Time2 = TxtSetTimeVMC2.Text.Replace(":", ".");
                Mat2Cost1 = (Convert.ToDouble(Time1) * Convert.ToDouble(TxtMhrVMC1.Text)) / Convert.ToDouble(TxtQty.Text);
                TxtStCostVMC1.Text = Mat2Cost1.ToString();
                Mat2Cost2 = (Convert.ToDouble(Time2) * Convert.ToDouble(TxtMhrVMC2.Text)) / Convert.ToDouble(TxtQty.Text);
                TxtStCostVMC2.Text = Mat2Cost2.ToString();

                if (TxtStCostVMC1.Text == "NaN")
                {
                    TxtStCostVMC1.Text = "0.00";
                }
                if (TxtStCostVMC2.Text == "NaN")
                {
                    TxtStCostVMC2.Text = "0.00";
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCNC2StCost_Click(object sender, EventArgs e)
        {
            try
            {
                SettingCost();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCNC3StCost_Click(object sender, EventArgs e)
        {
            try
            {
                SettingCost();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCNC1CyTime_KeyPress(object sender, KeyPressEventArgs e)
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
            //            SW.SWTime(keyascii, TxtCNC1CyTime);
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

        private void TxtCNC2CyTime_KeyPress(object sender, KeyPressEventArgs e)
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
            //            SW.SWTime(keyascii, TxtCNC2CyTime);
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

        private void TxtCNC3CyTime_KeyPress(object sender, KeyPressEventArgs e)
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
            //            SW.SWTime(keyascii, TxtCNC3CyTime);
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

        private void TxtCncMch1Cost_Click(object sender, EventArgs e)
        {
            SMachineCost();
        }

        private void SMachineCost()
        {
            try
            {
                Double MacCost1, MacCost2, MacCost3 = 0;
                if (TxtCNC1StCost.Text == "") TxtCNC1StCost.Text = "0.00";
                if (TxtCNC1CyTime.Text == "") TxtCNC1CyTime.Text = "0.00";
                if (TxtCNC1Mhr.Text == "") TxtCNC1Mhr.Text = "0.00";
                if (TxtCNC2StCost.Text == "") TxtCNC2StCost.Text = "0.00";
                if (TxtCNC2CyTime.Text == "") TxtCNC2CyTime.Text = "0.00";
                if (TxtCNC2Mhr.Text == "") TxtCNC2Mhr.Text = "0.00";
                if (TxtCNC3StCost.Text == "") TxtCNC3StCost.Text = "0.00";
                if (TxtCNC3CyTime.Text == "") TxtCNC3CyTime.Text = "0.00";
                if (TxtCNC3Mhr.Text == "") TxtCNC3Mhr.Text = "0.00";
                MacCost1 = Convert.ToDouble(TxtCNC1StCost.Text) + (Convert.ToDouble(TxtCNC1CyTime.Text) / 60 * Convert.ToDouble(TxtCNC1Mhr.Text));
                TxtCncMch1Cost.Text = MacCost1.ToString();

                MacCost2 = Convert.ToDouble(TxtCNC2StCost.Text) + (Convert.ToDouble(TxtCNC2CyTime.Text) / 60 * Convert.ToDouble(TxtCNC2Mhr.Text));
                TxtCncMch2Cost.Text = MacCost2.ToString();

                MacCost3 = Convert.ToDouble(TxtCNC3StCost.Text) + (Convert.ToDouble(TxtCNC3CyTime.Text) / 60 * Convert.ToDouble(TxtCNC3Mhr.Text));
                TxtCncMch3Cost.Text = MacCost3.ToString();


                if (TxtCncMch1Cost.Text == "NaN")
                {
                    TxtCncMch1Cost.Text = "0.00";
                }
                if (TxtCncMch2Cost.Text == "NaN")
                {
                    TxtCncMch2Cost.Text = "0.00";
                }
                if (TxtCncMch3Cost.Text == "NaN")
                {
                    TxtCncMch3Cost.Text = "0.00";
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCncMch2Cost_Click(object sender, EventArgs e)
        {
            SMachineCost();
        }

        private void TxtCncMch3Cost_Click(object sender, EventArgs e)
        {
            SMachineCost();
        }

        private void TxtSetTimeVMC1_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWTime(keyascii, TxtSetTimeVMC1);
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

        private void TxtSetTimeVMC2_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWTime(keyascii, TxtSetTimeVMC2);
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

        private void SMachineCostVMC()
        {
            try
            {
                if (TxtStCostVMC1.Text == "") TxtStCostVMC1.Text = "0.00";
                if (TxtCyTimeVMC1.Text == "") TxtCyTimeVMC1.Text = "0.00";
                if (TxtMhrVMC1.Text == "") TxtMhrVMC1.Text = "0.00";
                if (TxtStCostVMC2.Text == "") TxtStCostVMC2.Text = "0.00";
                if (TxtCyTimeVMC2.Text == "") TxtCyTimeVMC2.Text = "0.00";
                if (TxtMhrVMC2.Text == "") TxtMhrVMC2.Text = "0.00";
                Double MacCost1VMC, MacCost2VMC = 0;
                MacCost1VMC = Convert.ToDouble(TxtStCostVMC1.Text) + (Convert.ToDouble(TxtCyTimeVMC1.Text) / 60 * Convert.ToDouble(TxtMhrVMC1.Text));
                TxtMacCostVMC1.Text = MacCost1VMC.ToString();

                MacCost2VMC = Convert.ToDouble(TxtStCostVMC2.Text) + (Convert.ToDouble(TxtCyTimeVMC2.Text) / 60 * Convert.ToDouble(TxtMhrVMC2.Text));
                TxtMacCostVMC2.Text = MacCost2VMC.ToString();

                if (TxtMacCostVMC1.Text == "NaN")
                {
                    TxtMacCostVMC1.Text = "0.00";
                }
                if (TxtMacCostVMC2.Text == "NaN")
                {
                    TxtMacCostVMC2.Text = "0.00";
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtStCostVMC1_Click(object sender, EventArgs e)
        {
            try
            {
                SettingCostVMC();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtStCostVMC2_Click(object sender, EventArgs e)
        {
            try
            {
                SettingCostVMC();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMacCostVMC1_Click(object sender, EventArgs e)
        {
            SMachineCostVMC();
        }

        private void TxtMacCostVMC2_Click(object sender, EventArgs e)
        {
            SMachineCostVMC();
        }

        private void TxtCNC1CyTime_Leave(object sender, EventArgs e)
        {
            try
            {

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtProcessCst_Click(object sender, EventArgs e)
        {
           
        }

        private void TxtMhrVMC1_Click(object sender, EventArgs e)
        {

        }

        private void TxtMfgCost_Click(object sender, EventArgs e)
        {
            try
            {
              
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtProfit_Click(object sender, EventArgs e)
        {
            try
            {
              
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPackCost_Click(object sender, EventArgs e)
        {
            try
            {
              
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTrnsPrtCost_Click(object sender, EventArgs e)
        {
            try
            {
              
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInr_Click(object sender, EventArgs e)
        {
            try
            {
              
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ChkCnc1_CheckedChanged(object sender, EventArgs e)
        {
            try
            {
                if (ChkCnc1.Checked == true)
                {
                    SettingCost();
                    SMachineCost();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ChkCnc2_CheckedChanged(object sender, EventArgs e)
        {
            try
            {
                if (ChkCnc2.Checked == true)
                {
                    SettingCost();
                    SMachineCost();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ChkCnc3_CheckedChanged(object sender, EventArgs e)
        {
            try
            {
                if (ChkCnc3.Checked == true)
                {
                    SettingCost();
                    SMachineCost();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ChkVmc1_CheckedChanged(object sender, EventArgs e)
        {
            try
            {
                if (ChkVmc1.Checked == true)
                {
                    SettingCostVMC();
                    SMachineCostVMC();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ChkVmc2_CheckedChanged(object sender, EventArgs e)
        {
            try
            {
                if (ChkVmc2.Checked == true)
                {
                    SettingCostVMC();
                    SMachineCostVMC();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayHeaderTable(String ReqNo, String FlagType)
        {
            try
            {
                DataTable dth = new DataTable();

                dth = BL.SelReqQuot(ReqNo, "SelectHd", "", "");

                if (dth.Rows.Count > 0)
                {
                    if (StrAction == "Approve")
                    {
                        string sp = ReqNo;
                        string[] sps1;
                        sps1 = sp.Split("/".ToCharArray());

                        TxtLocCode.Text = sps1[0];
                        TxtReqNo.Text = sps1[1].Substring(3, 5);
                        TxtAccYr.Text = sps1[2];
                    }

                    TxtLocName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocCode.Text);
                    if (Convert.ToDateTime(dth.Rows[0]["ReqDate"]).ToString() != "")
                    {
                        TxtReqDt.Text = Convert.ToDateTime(dth.Rows[0]["ReqDate"]).ToString();
                    }
                    else
                    {
                        TxtReqDt.Text = "";
                    }
                    TxtPartNo.Text = dth.Rows[0]["PartNo"].ToString();
                    TxtPartName.Text = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", TxtPartNo.Text);
                    CmbFesi.Text = dth.Rows[0]["Feasibility"].ToString();
                    TxtReason.Text = dth.Rows[0]["Reason"].ToString();
                    if (Convert.ToDateTime(dth.Rows[0]["ReqQuotDate"]).ToString() != "")
                    {
                        TxtRfqDt.Text = Convert.ToDateTime(dth.Rows[0]["ReqQuotDate"]).ToString();
                    }
                    else
                    {
                        TxtRfqDt.Text = "";
                    }
                    if (Convert.ToDateTime(dth.Rows[0]["ReqRecDate"]).ToString() != "")
                    {
                        TxtRfqRecDt.Text = Convert.ToDateTime(dth.Rows[0]["ReqRecDate"]).ToString();
                    }
                    else
                    {
                        TxtRfqRecDt.Text = "";
                    }
                    TxtRfqSender.Text = dth.Rows[0]["ReqSender"].ToString();
                    TxtMailId.Text = dth.Rows[0]["MailId"].ToString();
                    TxtQty.Text = dth.Rows[0]["Qty"].ToString();
                    TxtInputOd.Text = dth.Rows[0]["InputOd"].ToString();
                    TxtInputId.Text = dth.Rows[0]["InputId"].ToString();
                    TxtInputLen.Text = dth.Rows[0]["InputLen"].ToString();
                    TxtRmWt.Text = dth.Rows[0]["RMWet"].ToString();
                    TxtLossFact.Text = dth.Rows[0]["LossFact"].ToString();
                    TxtRmInput.Text = dth.Rows[0]["RmInputWt"].ToString();
                    TxtRate.Text = dth.Rows[0]["Rate"].ToString();
                    TxtRmCost.Text = dth.Rows[0]["RMCost"].ToString();
                    TxtCuttingCost.Text = dth.Rows[0]["CuttingCost"].ToString();
                    TxtPreMCost.Text = dth.Rows[0]["PreMach"].ToString();
                    if (Convert.ToString(dth.Rows[0]["CNC1"].ToString()) == "1")
                    {
                        ChkCnc1.Checked = true;
                    }
                    else
                    {
                        ChkCnc1.Checked = false;
                    }
                    TxtCNC1Stime.Text = dth.Rows[0]["SetTimeCNC1"].ToString();
                    TxtCNC1Mhr.Text = dth.Rows[0]["MhrCNC1"].ToString();
                    TxtCNC1StCost.Text = dth.Rows[0]["SettingCostCNC1"].ToString();
                    TxtCNC1CyTime.Text = dth.Rows[0]["CyclTimeCNC1"].ToString();
                    TxtCncMch1Cost.Text = dth.Rows[0]["MachCostCNC1"].ToString();
                    if (Convert.ToString(dth.Rows[0]["CNC2"].ToString()) == "1")
                    {
                        ChkCnc2.Checked = true;
                    }
                    else
                    {
                        ChkCnc2.Checked = false;
                    }
                    TxtCNC2Stime.Text = dth.Rows[0]["SetTimeCNC2"].ToString();
                    TxtCNC2Mhr.Text = dth.Rows[0]["MhrCNC2"].ToString();
                    TxtCNC2StCost.Text = dth.Rows[0]["SettingCostCNC2"].ToString();
                    TxtCNC2CyTime.Text = dth.Rows[0]["CyclTimeCNC2"].ToString();
                    TxtCncMch2Cost.Text = dth.Rows[0]["MachCostCNC2"].ToString();
                    if (Convert.ToString(dth.Rows[0]["CNC3"].ToString()) == "1")
                    {
                        ChkCnc3.Checked = true;
                    }
                    else
                    {
                        ChkCnc3.Checked = false;
                    }
                    TxtCNC3Stime.Text = dth.Rows[0]["SetTimeCNC3"].ToString();
                    TxtCNC3Mhr.Text = dth.Rows[0]["MhrCNC3"].ToString();
                    TxtCNC3StCost.Text = dth.Rows[0]["SettingCostCNC3"].ToString();
                    TxtCNC3CyTime.Text = dth.Rows[0]["CyclTimeCNC3"].ToString();
                    TxtCncMch3Cost.Text = dth.Rows[0]["MachCostCNC3"].ToString();
                    if (Convert.ToString(dth.Rows[0]["VMC1"].ToString()) == "1")
                    {
                        ChkVmc1.Checked = true;
                    }
                    else
                    {
                        ChkVmc1.Checked = false;
                    }
                    TxtSetTimeVMC1.Text = dth.Rows[0]["SetTimeVMC1"].ToString();
                    TxtMhrVMC1.Text = dth.Rows[0]["MhrVMC1"].ToString();
                    TxtStCostVMC1.Text = dth.Rows[0]["SettingCostVMC1"].ToString();
                    TxtCyTimeVMC1.Text = dth.Rows[0]["CyclTimeVMC1"].ToString();
                    TxtMacCostVMC1.Text = dth.Rows[0]["MachCostVMC1"].ToString();
                    if (Convert.ToString(dth.Rows[0]["VMC2"].ToString()) == "1")
                    {
                        ChkVmc2.Checked = true;
                    }
                    else
                    {
                        ChkVmc2.Checked = false;
                    }
                    TxtSetTimeVMC2.Text = dth.Rows[0]["SetTimeVMC2"].ToString();
                    TxtMhrVMC2.Text = dth.Rows[0]["MhrVMC2"].ToString();
                    TxtStCostVMC2.Text = dth.Rows[0]["SettingCostVMC2"].ToString();
                    TxtCyTimeVMC2.Text = dth.Rows[0]["CyclTimeVMC2"].ToString();
                    TxtMacCostVMC2.Text = dth.Rows[0]["MachCostVMC2"].ToString();
                    TxtBur.Text = dth.Rows[0]["Burnishing"].ToString();
                    TxtEnc.Text = dth.Rows[0]["ENC"].ToString();
                    TxtHardFc.Text = dth.Rows[0]["HardFace"].ToString();
                    TxtCrPlat.Text = dth.Rows[0]["CrPlat"].ToString();
                    TxtNdt.Text = dth.Rows[0]["NDT"].ToString();
                    TxtHeatTrt.Text = dth.Rows[0]["HeatTreat"].ToString();
                    TxtPmiCost.Text = dth.Rows[0]["PMI"].ToString();
                    TxtProcessCst.Text = dth.Rows[0]["Process"].ToString();
                    TxtMfgCost.Text = dth.Rows[0]["Manufact"].ToString();
                    TxtPackCost.Text = dth.Rows[0]["Packing"].ToString();
                    TxtTrnsPrtCost.Text = dth.Rows[0]["TrnasPort"].ToString();
                    TxtProfit.Text = dth.Rows[0]["OH"].ToString();
                    TxtPckPer.Text = dth.Rows[0]["PackPer"].ToString();
                    TxtTransPer.Text = dth.Rows[0]["TransPer"].ToString();
                    TxtInr.Text = dth.Rows[0]["CostInr"].ToString();
                    TxtUsd.Text = dth.Rows[0]["USD"].ToString();
                    TxtEstCost.Text = dth.Rows[0]["TotalEst"].ToString();
                    TxtLeadTime.Text = dth.Rows[0]["LeadTime"].ToString();
                    TxtDrwNo.Text = dth.Rows[0]["DrwaingNo"].ToString();
                    TxtDocNo.Text = dth.Rows[0]["DocNo"].ToString();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TbCntrl_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCntrl.SelectedTab.Text == "Edit")
                {
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    FillGrid("FillGrid1");
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FillGrid(String Type)
        {
            try
            {
                DataTable dtfil = new DataTable();
                GrdRFQ.Rows.Count = 1;

                dtfil = BL.SelReqQuot(TxtSReqNo.Text, Type, "", "");

                if (dtfil.Rows.Count > 0)
                {
                    for (int i = 0; i < dtfil.Rows.Count; i++)
                    {
                        GrdRFQ.Rows.Add();
                        GrdRFQ[i + 1, 1] = dtfil.Rows[i]["ReqNo"].ToString();
                        GrdRFQ[i + 1, 2] = Convert.ToDateTime(dtfil.Rows[i]["ReqDate"]).ToString("dd/MM/yyyy");
                        GrdRFQ[i + 1, 3] = dtfil.Rows[i]["PartNo"].ToString();
                    } 
                    SW.SWRowHeaderNoComp(GrdRFQ);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdType_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                int Selectedrow = GrdRFQ.Row;
                if (GrdRFQ.MouseRow > 0)
                {
                    if (Convert.ToString(GrdRFQ[Selectedrow, 1]) != "")
                    {
                        if (GrdRFQ.ColSel == 4)
                        {

                           
                            StrAction = "Update";
                            BtnSubmit.Text = "&Update";

                            string sp = Convert.ToString(GrdRFQ[Selectedrow, 1]);
                            string[] sps;
                            sps = sp.Split("/".ToCharArray());

                            TxtLocCode.Text = sps[0];
                            TxtReqNo.Text = sps[1].Substring(3, 5);
                            TxtAccYr.Text = sps[2];

                            TxtLocCode.Text = Convert.ToString(GrdRFQ[Selectedrow, 1]);
                            TxtReqNo.Text = Convert.ToString(GrdRFQ[Selectedrow, 1]);
                            DisplayHeaderTable(Convert.ToString(GrdRFQ[Selectedrow, 1]), "SelectHD");
                            TbCntrl.SelectedTab = TabPg1;
                            SW.SWFormButtonStatus(this, "Update");
                        }
                        else if (GrdRFQ.ColSel == 5)
                        {
                            
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.SelReqQuot(Convert.ToString(GrdRFQ[Selectedrow, 1]), "Delete", "","");
                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                if (StrDeleteErrorResult == "547")
                                {
                                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                }
                                else if (StrDeleteErrorResult == "No Error")
                                {
                                    MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                }
                                else
                                {
                                    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                }
                                TxtSReqNo.Clear();
                                SW.SWCntrlsClear(this);
                                FillGrid("FillGrid1");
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

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                FillGrid("SelectAll");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SWCntrlsClear(this);
                FillGrid("FillGrid1");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSReqNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ReqNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ReqForQuot");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSReqNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ReqNo");
                    FrmView fv = new FrmView(this, "ReqForQuot");
                    fv.Show(this);
                }
                e.Handled = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSReqNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ReqNo");
                        FrmView fv = new FrmView(this, "ReqForQuot");
                        fv.Show(this);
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

        private void CostCal()
        {
            try
            {
                // ---------------------------- Process Cost -------------------------------//

                Double ProcessCost = 0;

                if (TxtCuttingCost.Text == "") TxtCuttingCost.Text = "0.00";
                if (TxtPreMCost.Text == "") TxtPreMCost.Text = "0.00";
                if (TxtCncMch1Cost.Text == "") TxtCncMch1Cost.Text = "0.00";
                if (TxtCncMch3Cost.Text == "") TxtCncMch3Cost.Text = "0.00";
                if (TxtMacCostVMC1.Text == "") TxtMacCostVMC1.Text = "0.00";
                if (TxtMacCostVMC2.Text == "") TxtMacCostVMC2.Text = "0.00";
                if (TxtBur.Text == "") TxtBur.Text = "0.00";
                if (TxtEnc.Text == "") TxtEnc.Text = "0.00";
                if (TxtHardFc.Text == "") TxtHardFc.Text = "0.00";
                if (TxtCrPlat.Text == "") TxtCrPlat.Text = "0.00";
                if (TxtNdt.Text == "") TxtNdt.Text = "0.00";
                if (TxtHeatTrt.Text == "") TxtHeatTrt.Text = "0.00";
                if (TxtPmiCost.Text == "") TxtPmiCost.Text = "0.00";
                if (TxtCncMch2Cost.Text == "") TxtCncMch2Cost.Text = "0.00";

                ProcessCost = (Convert.ToDouble(TxtCuttingCost.Text) + Convert.ToDouble(TxtPreMCost.Text) + Convert.ToDouble(TxtCncMch1Cost.Text) + Convert.ToDouble(TxtCncMch2Cost.Text) + Convert.ToDouble(TxtCncMch3Cost.Text) +
                             Convert.ToDouble(TxtMacCostVMC1.Text) + Convert.ToDouble(TxtMacCostVMC2.Text) + Convert.ToDouble(TxtBur.Text) + Convert.ToDouble(TxtEnc.Text) + Convert.ToDouble(TxtHardFc.Text) +
                             Convert.ToDouble(TxtCrPlat.Text) + Convert.ToDouble(TxtNdt.Text) + Convert.ToDouble(TxtHeatTrt.Text) + Convert.ToDouble(TxtPmiCost.Text));

                TxtProcessCst.Text = ProcessCost.ToString();

                if (TxtProcessCst.Text == "NaN")
                {
                    TxtProcessCst.Text = "0.00";
                }

                // ---------------------------- Manufact Cost -----------------------------//

                Double MfgCost = 0;

                if (TxtRmCost.Text == "") TxtRmCost.Text = "0.00";
                if (TxtProcessCst.Text == "") TxtProcessCst.Text = "0.00";

                MfgCost = Convert.ToDouble(TxtRmCost.Text) + Convert.ToDouble(TxtProcessCst.Text);

                TxtMfgCost.Text = MfgCost.ToString();

                if (TxtMfgCost.Text == "NaN")
                {
                    TxtMfgCost.Text = "0.00";
                }

                // ---------------------------- Packing Cost ------------------------------//

                Double PackCost = 0;

                if (TxtMfgCost.Text == "") TxtMfgCost.Text = "0.00";
                if (TxtPckPer.Text == "") TxtPckPer.Text = "1";

                PackCost = (Convert.ToDouble(TxtMfgCost.Text)) / (Convert.ToDouble(TxtPckPer.Text));

                TxtPackCost.Text = PackCost.ToString();

                if (TxtPackCost.Text == "NaN")
                {
                    TxtPackCost.Text = "0.00";
                }

                // ---------------------------- Transport Cost -----------------------------//

                Double TransCost = 0;

                if (TxtMfgCost.Text == "") TxtMfgCost.Text = "1";
                if (TxtPckPer.Text == "") TxtPckPer.Text = "1";
                if (TxtTransPer.Text == "") TxtTransPer.Text = "1";

                TransCost = ((Convert.ToDouble(TxtMfgCost.Text)) / (Convert.ToDouble(TxtTransPer.Text))) / 100;

                TxtTrnsPrtCost.Text = TransCost.ToString();


                if (TxtTrnsPrtCost.Text == "NaN")
                {
                    TxtTrnsPrtCost.Text = "0.00";
                }

                // ----------------------------OH Per --------------------------------------//

                Double OHPro = 0;

                if (TxtRmCost.Text == "") TxtRmCost.Text = "0.00";
                if (TxtProcessCst.Text == "") TxtProcessCst.Text = "0.00";

                OHPro = (Convert.ToDouble(TxtRmCost.Text) / 5) + (Convert.ToDouble(TxtProcessCst.Text) / 10);

                TxtProfit.Text = OHPro.ToString();

                if (TxtProfit.Text == "NaN")
                {
                    TxtProfit.Text = "0.00";
                }

                // ----------------------------Inr Cost -------------------------------------//
                Double InrCost = 0;

                if (TxtMfgCost.Text == "") TxtMfgCost.Text = "0.00";
                if (TxtPackCost.Text == "") TxtPackCost.Text = "0.00";
                if (TxtTrnsPrtCost.Text == "") TxtTrnsPrtCost.Text = "0.00";
                if (TxtProfit.Text == "") TxtProfit.Text = "0.00";
                if (TxtPckPer.Text == "") TxtPckPer.Text = "0.00";

                InrCost = ((Convert.ToDouble(TxtMfgCost.Text)) / (Convert.ToDouble(TxtPckPer.Text))) * 100;

                TxtInr.Text = InrCost.ToString();

                if (TxtInr.Text == "NaN")
                {
                    TxtInr.Text = "0.00";
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtBur_Validated(object sender, EventArgs e)
        {
            try
            {
                CostCal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtBur_Leave(object sender, EventArgs e)
        {
            try
            {
                CostCal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEnc_Validated(object sender, EventArgs e)
        {

        }

        private void TxtEnc_TextChanged(object sender, EventArgs e)
        {
            try
            {
                CostCal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEnc_Leave(object sender, EventArgs e)
        {
            try
            {
                CostCal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtBur_TextChanged(object sender, EventArgs e)
        {
            try
            {
                CostCal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtHardFc_TextChanged(object sender, EventArgs e)
        {
            try
            {
                CostCal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtHardFc_Leave(object sender, EventArgs e)
        {
            try
            {
                CostCal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCrPlat_TextChanged(object sender, EventArgs e)
        {
            try
            {
                CostCal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCrPlat_Leave(object sender, EventArgs e)
        {
            try
            {
                CostCal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtNdt_TextChanged(object sender, EventArgs e)
        {
            try
            {
                CostCal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtNdt_Leave(object sender, EventArgs e)
        {
            try
            {
                CostCal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtHeatTrt_TextChanged(object sender, EventArgs e)
        {
            try
            {
                CostCal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtHeatTrt_Leave(object sender, EventArgs e)
        {
            try
            {
                CostCal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPmiCost_TextChanged(object sender, EventArgs e)
        {
            try
            {
                CostCal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPmiCost_Leave(object sender, EventArgs e)
        {
            try
            {
                CostCal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtQty_TextChanged(object sender, EventArgs e)
        {
            RmWtCalculation();
        }

        private void TxtInputOd_TextChanged(object sender, EventArgs e)
        {
            RmWtCalculation();
        }

        private void TxtInputId_TextChanged(object sender, EventArgs e)
        {
            RmWtCalculation();
        }

        private void TxtQty_Leave(object sender, EventArgs e)
        {
            RmWtCalculation();
        }

        private void TxtInputOd_LocationChanged(object sender, EventArgs e)
        {

        }

        private void TxtInputOd_Leave(object sender, EventArgs e)
        {
            RmWtCalculation();
        }

        private void TxtInputId_Leave(object sender, EventArgs e)
        {
            RmWtCalculation();
        }

        public void call()
        {
            StrAction = "Approve";
            BtnSubmit.Text = "&Approve";
        }

        private void RFQApprove()
        {
            try
            {

                DataTable dt = new DataTable();
                dt = BL.SelReqQuot(ReqNoChk, "RFQApprove", CmbStatus.Text, MdlAuto.StrUserName);
                if (dt.Rows.Count > 0)
                {
                    MessageBox.Show(dt.Rows[0][0].ToString(), SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    SW.SWCntrlsClear(this);
                    this.Close();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnCancl_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtUsd_TextChanged(object sender, EventArgs e)
        {
            try
            {
                Double TotalEst = 0.00;
                if (TxtInr.Text == "") TxtInr.Text = "0.00";
                if (TxtUsd.Text == "") TxtUsd.Text = "0.00";

                TotalEst = Convert.ToDouble(TxtInr.Text) / Convert.ToDouble(TxtUsd.Text);

                TxtEstCost.Text = TotalEst.ToString();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
    }
}
