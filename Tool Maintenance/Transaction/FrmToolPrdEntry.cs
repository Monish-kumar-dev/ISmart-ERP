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

namespace SWOT_MFG
{
    public partial class FrmToolPrdEntry : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        String StrAction, StrErrorResult, TmpInc;
        Blayer BL = new Blayer();
        String  ErrorResult;
        int _intIncNo;
        DataTable PageDt = new DataTable();
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;
        DataTable dt = new DataTable();
       
        public FrmToolPrdEntry()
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
        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "LOCATION":
                    SW.SWComSearch("T002_ToolBomCallSearch", "LOCATION", "LOCATION", "", "", "", "", "", "", "", "", "");
                    break;
                case "Prdentry":
                    SW.SWComSearch("T002_ToolBomCallSearch", "Prdentry", "Prdentry", "", "", "", "", "", "", "", "", "");
                    break;
                case "Operation":
                   
                    SW.SWComSearch("T002_ToolBomCallSearch", "Operation", "Operation", TxtWoNo.Text, "", "", "", "", "", "", "", "");
                    break;

                case "OperationAss":
                    SW.SWComSearch("T002_ToolBomCallSearch", "OperationAss", "OperationAss", TxtWoNo.Text, TxtItemCode.Text, "", "", "", "", "", "", "");
                    break;
                case "Operator":
                   
                    SW.SWComSearch("T002_ToolBomCallSearch", "Operator", "Operator", "", "", "", "", "", "", "", "", "");
                    break;
                case "Machine":
                    SW.SWComSearch("T002_ToolBomCallSearch", "Machine", "Machine", "", "", "", "", "", "", "", "", "");
                    break;
                case "PrdLocation":
                    SW.SWComSearch("T002_ToolBomCallSearch", "PrdLocation", "PrdLocation", TxtSPrdNo.Text, "", "", "", "", "", "", "", "");
                    break;
                case "PrdNo":
                    SW.SWComSearch("T002_ToolBomCallSearch", "PrdNo", "PrdNo", TxtELocationCode.Text, "", "", "", "", "", "", "", "");
                    break;

            }
        }
        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {

            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {

                case "LOCATION":
                    TxtLocCode.Text = FrmViewNew.listvar;
                    TxtLocName.Text = FrmViewNew.ListSubVar;
                    CodeGen();
                    break;
                case "Prdentry":
                    TxtWoNo.Text = FrmViewNew.listvar;
                    TxtWoDate.Text = Convert.ToDateTime(FrmViewNew.ListSubVar).ToString("dd/MM/yyyy");
                    TxtMould.Text = FrmViewNew.ListSubVar1;
                    txtMouldName.Text = FrmViewNew.ListSubVar2;
              
                    break;
                case "Operation":
                           
                        TxtItemCode.Text = FrmViewNew.listvar;
                        TxtItemName.Text = FrmViewNew.ListSubVar;
                        TxtOpcode.Text = FrmViewNew.ListSubVar1;
                        TxtOperationName.Text = FrmViewNew.ListSubVar2;
                        PndQty.Text = FrmViewNew.ListSubVar3;
                        txtQuantity.Text = FrmViewNew.ListSubVar3;
                        String Firstoperation = "";
                       
                        Firstoperation = SW.SWGet_NameThree("FirstOpeartion", "T002_ToolFlowProcessInner", "OperationCode", TxtOpcode.Text, "ItemCode", TxtItemCode.Text, "InternalWoNo", TxtWoNo.Text);
                        if (TxtMould.Text != TxtItemCode.Text)
                        {
                            if (Firstoperation == "1")
                            {

                                dt = BL.SelectToolProduction(TxtItemCode.Text, TxtWoNo.Text, "ShowIssue", TxtLocCode.Text);
                                if (dt.Rows.Count > 0)
                                {
                                    GrdStockDetails.Rows.Count = 1;
                                    for (int i = 0; i < dt.Rows.Count; i++)
                                    {
                                        GrdStockDetails.Rows.Add();
                                        GrdStockDetails[i + 1, 1] = dt.Rows[i]["ItemCode"].ToString();
                                        GrdStockDetails[i + 1, 2] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "Itemcode", dt.Rows[i]["ItemCode"].ToString());
                                        GrdStockDetails[i + 1, 3] = dt.Rows[i]["IssueQty"].ToString();
                                        if (dt.Rows[i]["CategoryCode"].ToString() == "Manfacturing")
                                        {
                                            GrdStockDetails[i + 1, 4] = true;
                                            GrdStockDetails[i + 1, 5] = dt.Rows[i]["IssueQty"].ToString();
                                        }
                                        else
                                        {
                                            GrdStockDetails[i + 1, 4] = false;
                                            GrdStockDetails[i + 1, 5] = "0.00";
                                        }


                                        GrdStockDetails[i + 1, 6] = dt.Rows[i]["CategoryCode"].ToString();
                                    }
                                    SW.SWRowHeaderNoComp(GrdStockDetails);
                                }

                            }
                            else
                            {

                                dt = BL.SelectToolProduction(TxtItemCode.Text, TxtWoNo.Text, "ShowPart", TxtLocCode.Text);
                                if (dt.Rows.Count > 0)
                                {
                                    GrdStockDetails.Rows.Count = 1;
                                    for (int i = 0; i < dt.Rows.Count; i++)
                                    {
                                        GrdStockDetails.Rows.Add();
                                        GrdStockDetails[i + 1, 1] = dt.Rows[i]["ItemCode"].ToString();
                                        GrdStockDetails[i + 1, 2] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "Itemcode", dt.Rows[i]["ItemCode"].ToString());
                                        GrdStockDetails[i + 1, 3] = dt.Rows[i]["Quantity"].ToString();
                                        if (dt.Rows[i]["CategoryCode"].ToString() == "Manfacturing")
                                        {
                                            GrdStockDetails[i + 1, 4] = true;
                                            GrdStockDetails[i + 1, 5] = dt.Rows[i]["Quantity"].ToString();
                                        }
                                        else
                                        {
                                            GrdStockDetails[i + 1, 4] = false;
                                            GrdStockDetails[i + 1, 5] = "0.00";
                                        }
                                        GrdStockDetails[i + 1, 6] = dt.Rows[i]["CategoryCode"].ToString();
                                    }
                                    SW.SWRowHeaderNoComp(GrdStockDetails);
                                }


                            }
                        }
                        else
                        {
                            dt = BL.SelectToolProduction(TxtItemCode.Text, TxtWoNo.Text, "ShowAllNew", TxtLocCode.Text);
                            if (dt.Rows.Count > 0)
                            {
                                GrdStockDetails.Rows.Count = 1;
                                for (int i = 0; i < dt.Rows.Count; i++)
                                {
                                    GrdStockDetails.Rows.Add();
                                    GrdStockDetails[i + 1, 1] = dt.Rows[i]["ItemCode"].ToString();
                                    GrdStockDetails[i + 1, 2] = dt.Rows[i]["ItemName"].ToString();
                                    GrdStockDetails[i + 1, 3] = dt.Rows[i]["IssueQty"].ToString();
                                    //if (dt.Rows[i]["CategoryCode"].ToString() == "Manfacturing")
                                    //{
                                    //    GrdStockDetails[i + 1, 4] = true;
                                    //    GrdStockDetails[i + 1, 5] = dt.Rows[i]["Quantity"].ToString();
                                    //}
                                    //else
                                    //{
                                       GrdStockDetails[i + 1, 4] = false;
                                        GrdStockDetails[i + 1, 5] = "0.00";
                                    //}
                                    GrdStockDetails[i + 1, 6] = dt.Rows[i]["CategoryCode"].ToString();
                                }
                                SW.SWRowHeaderNoComp(GrdStockDetails);
                            }
                        }
                        break;
                case "OperationAss": 
                    TxtOpcode.Text = FrmViewNew.listvar; 
                        TxtOperationName.Text = FrmViewNew.ListSubVar;
                        PndQty.Text = FrmViewNew.ListSubVar1;
                        txtQuantity.Text = FrmViewNew.ListSubVar1;
                    

                    break;
                case "Operator":
                    TxtOperatorCode.Text = FrmViewNew.listvar;
                    TxtOperatorName.Text = FrmViewNew.ListSubVar;
                    break;
                case "Machine":
                    TxtMachineCode.Text = FrmViewNew.listvar;
                    TxtMachineName.Text = FrmViewNew.ListSubVar;
                    break;
                case "PrdLocation":
                    TxtELocationCode.Text = FrmViewNew.listvar;
                    TxtELocationName.Text = FrmViewNew.ListSubVar;
                    break;
                case "PrdNo":
                    TxtSPrdNo.Text = FrmViewNew.listvar;
                    break;


            }

        }
     

        private void FrmFlowProcess_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Tool Maintenance", "Tool Production Entry");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
        }
        private void CodeGen()
        {
            if (TxtLocCode.Text != "")
            {
                _intIncNo = SW.SWGetMaxCode("Tbl_ToolPrdEntHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocCode.Text);              
                TxtprodEntNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                TxtAccyear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                TxtProdDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            }
        }

       
        private void TxtLocCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("LOCATION");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolProduction");
            FrmV.ShowDialog(this);
        }

        private void TxtLocCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("LOCATION");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolProduction");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtLocCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("LOCATION");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolProduction");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void TxtLocCode_Enter(object sender, EventArgs e)
        {
            lblhelp1.Visible = true;
        }

        private void TxtLocCode_Leave(object sender, EventArgs e)
        {
            lblhelp1.Visible = false;
        }

        private void TxtWoNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Prdentry");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolProduction");
            FrmV.ShowDialog(this);
        }

        private void TxtWoNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Prdentry");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolProduction");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtWoNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Prdentry");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolProduction");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void TxtWoNo_Enter(object sender, EventArgs e)
        {
            label3.Visible = true;
        }

        private void TxtWoNo_Leave(object sender, EventArgs e)
        {
            label3.Visible = false;
        }

        private void TxtMould_KeyDown(object sender, KeyEventArgs e)
        {

        }

        private void TxtMould_MouseDoubleClick(object sender, MouseEventArgs e)
        {

        }

        private void TxtOpcode_DoubleClick(object sender, EventArgs e)
        {
            if (ChkAssembly.Checked == true)
            {

                Callsearch("OperationAss");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolProduction");
                FrmV.ShowDialog(this);
            }
        }

        private void TxtOpcode_KeyDown(object sender, KeyEventArgs e)
        {
            if (ChkAssembly.Checked == true)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("OperationAss");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolProduction");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
        }

        private void TxtOpcode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (ChkAssembly.Checked == true)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("OperationAss");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolProduction");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
        }

        private void txtsdt_Enter(object sender, EventArgs e)
        {

        }

        private void txtsdt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((StrAction == "Save") )
                {
                    int keyascii = 0;
                    keyascii = Convert.ToInt32(e.KeyChar);
                    if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                    {
                        if (SW.SWDateChar(keyascii) != 0)
                        {
                            e.Handled = true;
                            SW.SWDate(keyascii, txtsdt);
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
                else
                {
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }          
        }

        private void txtsdt_Leave(object sender, EventArgs e)
        {
       
            if (txtsdt.Text != "")
            {
                if (txtsdt.Text.Length < 10)
                {
                    SW.IsDate(txtsdt.Text);
                    txtsdt.Clear();
                    txtsdt.Focus();
                }
              
            }
        }

        private void txtfdt_Enter(object sender, EventArgs e)
        {

        }

        private void txtfdt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((StrAction == "Save") && (!string.IsNullOrEmpty(txtsdt.Text)))
                {
                    int keyascii = 0;
                    keyascii = Convert.ToInt32(e.KeyChar);
                    if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                    {
                        if (SW.SWDateChar(keyascii) != 0)
                        {
                            e.Handled = true;
                            SW.SWDate(keyascii, txtfdt);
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
                else
                {
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void txtfdt_Leave(object sender, EventArgs e)
        {
           
            if (txtfdt.Text != "")
            {
                if (txtfdt.Text.Length < 10)
                {
                    SW.IsDate(txtfdt.Text);
                    txtfdt.Clear();
                    txtfdt.Focus();
                }
                if (StrAction == "Save")
                {
                    if (!string.IsNullOrEmpty(txtsdt.Text))
                    {
                        DateTime StartDate = DateTime.Parse(Convert.ToString(txtsdt.Text));
                        DateTime FinalDate = DateTime.Parse(Convert.ToString(txtfdt.Text));
                        int result = DateTime.Compare(StartDate, FinalDate);
                        if (result > 0)
                        {
                            MessageBox.Show("Final Date Should Not Less Than Start Date", SW.strCompanyName);
                            txtfdt.Clear();
                            txtfdt.Focus();
                        }
                    }
                    else
                    {
                        MessageBox.Show("Please Select Start Date", SW.strCompanyName);
                        txtsdt.Focus();
                    }
                }
            }
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                txtsdt.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");      
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP1_Validated(object sender, EventArgs e)
        {
            if (txtsdt.Text == "")
            {
                MessageBox.Show("Start Date should not be empty", SW.strCompanyName);
                txtsdt.Focus();
            }
            if (txtsdt.Text != "")
            {
                if (txtsdt.Text.Length < 10)
                {
                    SW.IsDate(txtsdt.Text);
                    txtsdt.Clear();
                    txtsdt.Focus();
                }
                if (StrAction == "Save")
                {


                    if (!String.IsNullOrEmpty(Convert.ToString(txtfdt.Text)))
                    {
                          
                            DateTime FinalDate = DateTime.Parse(Convert.ToString(txtfdt.Text));
                            DateTime StartDate = DateTime.Parse(Convert.ToString(txtsdt.Text));

                            
                            int SResult = DateTime.Compare(FinalDate, StartDate);
                            if (SResult < 0)
                            {
                                MessageBox.Show("Start Date Should Not Greater Than Final Date", SW.strCompanyName);
                                txtsdt.Clear();
                                txtsdt.Focus();
                            }
                        }
                        //else
                        //{
                        //    MessageBox.Show("Please Select Start Date", SW.strCompanyName);
                        //    txtsdt.Focus();
                        //}
                  
                }
            }
        }

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                if (!string.IsNullOrEmpty(txtsdt.Text))
                {
                    txtfdt.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
                    txtfdt.Focus();
                }
                else
                {
                    MessageBox.Show("Start Date should not be empty", SW.strCompanyName);
                    txtsdt.Focus();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP2_Validated(object sender, EventArgs e)
        {
            if (txtfdt.Text == "")
            {
                MessageBox.Show("Final Date should not be empty", SW.strCompanyName);
                txtfdt.Focus();
            }
            else
            {
                try
                {
                    int diff;
                    DateTime stdate = DateTime.ParseExact(txtsdt.Text, "dd/MM/yyyy", null);
                    DateTime endate = DateTime.ParseExact(txtfdt.Text, "dd/MM/yyyy", null);
                    diff = DateTime.Compare(endate, stdate);
                    if (diff < 0)
                    {
                        MessageBox.Show("Invalid Date. Final Date should not be less than Start Date", SW.strCompanyName);

                        txtfdt.Focus();
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.ToString());
                }
            } 
        }

        private void txtst_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    if (txtsdt.Text != "")
                    {
                        int keyascii = 0;
                        keyascii = Convert.ToInt32(e.KeyChar);
                        if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                        {
                            if (SW.SWDateChar(keyascii) != 0)
                            {
                                e.Handled = true;
                                SW.SWTime(keyascii, txtst);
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
                    else
                    {
                        MessageBox.Show("Enter Start Date", SW.strCompanyName);
                        e.Handled = true;
                        txtsdt.Focus();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtst_Leave(object sender, EventArgs e)
        {
            if (txtst.Text != "")
            {
                System.Text.RegularExpressions.Regex rTime = new System.Text.RegularExpressions.Regex(@"[0-2][0-9]\:[0-6][0-9]");
                if (txtst.Text.Length > 0)
                {
                    if (!rTime.IsMatch(txtst.Text))
                    {
                        MessageBox.Show("Please provide the time in hh:mm format", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        txtst.Clear();
                        txtst.Focus();
                    }
                    
                }

            }
        }

        private void txtft_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    if (txtst.Text != "")
                    {
                        if (txtfdt.Text != "")
                        {
                            int keyascii = 0;
                            keyascii = Convert.ToInt32(e.KeyChar);
                            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                            {
                                if (SW.SWDateChar(keyascii) != 0)
                                {
                                    e.Handled = true;
                                    SW.SWTime(keyascii, txtft);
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
                        else
                        {
                            MessageBox.Show("Enter Fianl Date", SW.strCompanyName);
                            e.Handled = true;
                            txtfdt.Focus();
                        }
                    }
                    else
                    {
                        MessageBox.Show("Enter Start Time", SW.strCompanyName);
                        e.Handled = true;
                        txtst.Focus();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtft_Leave(object sender, EventArgs e)
        {
            if (txtft.Text != "")
            {
                System.Text.RegularExpressions.Regex rTime = new System.Text.RegularExpressions.Regex(@"[0-2][0-9]\:[0-6][0-9]");
                if (txtft.Text.Length > 0)
                {
                    if (!rTime.IsMatch(txtft.Text))
                    {
                        MessageBox.Show("Please provide the time in hh:mm format", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        txtft.Clear();
                        txtft.Focus();
                    }
                    else
                    {
                        if (txtst.Text != "")
                        {
                            if (((txtst.Text != "") && (txtsdt.Text != "")) && ((txtfdt.Text != "") && (txtft.Text != "")))
                            {
                                DateTime StartDate = DateTime.Parse(Convert.ToString(txtsdt.Text) + " " + Convert.ToString(txtst.Text));
                                DateTime FinalDate = DateTime.Parse(Convert.ToString(txtfdt.Text) + " " + Convert.ToString(txtft.Text));

                                TimeSpan t = FinalDate - StartDate;
                                Double Hours = t.TotalHours;

                                String TotalHours = Convert.ToString(Hours);

                                if (TotalHours.Contains(".") == true)
                                {

                                }
                                else
                                {
                                    TotalHours = TotalHours + ".0";
                                }

                                string[] Hrs;
                                Hrs = TotalHours.Split(".".ToCharArray());

                                Double Mins = 0.00;
                                Mins = (Convert.ToDouble("." + Hrs[1]) * 60);
                                String Minutes = "";
                                Double MM = 0.00;
                                if ((Mins < 10) && (Mins >= 0))
                                {
                                    Minutes = "0" + Convert.ToString(Mins);
                                    MM = Math.Round(Convert.ToDouble(Minutes));
                                    txtshr.Text = Hrs[0] + ":0" + MM;
                                }
                                else
                                {
                                    txtshr.Text = Hrs[0] + ":" + Math.Round(Mins, 0);
                                }


                                int result = DateTime.Compare(StartDate, FinalDate);
                                if (result == 0)
                                {
                                    DateTime STime = Convert.ToDateTime(txtst.Text);

                                    DateTime FTime = Convert.ToDateTime(txtft.Text);

                                    int TimeResult = DateTime.Compare(STime, FTime);

                                    if (TimeResult >= 0)
                                    {
                                        MessageBox.Show("EndTime Should Not Equal/Less Than StartTime", SW.strCompanyName);
                                        txtft.Clear();
                                        txtft.Focus();
                                    }

                                }
                             
                            }

                        }
                    }
                }

            }
        }

        private void TxtMachineCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Machine");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolProduction");
            FrmV.ShowDialog(this);
        }

        private void TxtMachineCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Machine");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolProduction");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtMachineCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Machine");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolProduction");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void TxtOperatorCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Operator");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolProduction");
            FrmV.ShowDialog(this);
        }

        private void TxtOperatorCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Operator");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolProduction");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtOperatorCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Operator");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolProduction");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";

                    String name = SW.SWGet_Name("ItemName", "Tbl_itemhd", "itemcode", TxtItemCode.Text);
                    if (name!="")
                    {
                        String Firstoperation = "";
                        Firstoperation = SW.SWGet_NameThree("FirstOpeartion", "T002_ToolFlowProcessInner", "OperationCode", TxtOpcode.Text, "ItemCode", TxtItemCode.Text, "InternalWoNo", TxtWoNo.Text);
                        if (TxtMould.Text != TxtItemCode.Text)
                        {
                            Double StkQty = 0.00, NeedQty = 0.00, PrevOPNo = 0, OldQty = 0, ProdQty = 0;
                            if (Firstoperation == "1")
                            {
                                Double Norms = 0.00;

                                Norms = Convert.ToDouble(SW.SWGet_NameTwo("QtyinNos", "T001_ToolBomDT", "ItemCode", TxtItemCode.Text, "InternalWoNo", TxtWoNo.Text));
                                String Material = SW.SWGet_NameTwo("MaterialCode", "T001_ToolBomDT", "ItemCode", TxtItemCode.Text, "InternalWoNo", TxtWoNo.Text);
                                DataTable dt = new DataTable();
                                dt = BL.SelectToolProduction(Material, TxtWoNo.Text, "Firstop", TxtLocCode.Text);
                                if (dt.Rows.Count > 0)
                                {
                                    StkQty = Convert.ToDouble(dt.Rows[0]["Qty"].ToString());
                                }
                                NeedQty = Norms * Convert.ToDouble(txtQuantity.Text);
                                if (StkQty < NeedQty)
                                {
                                    MessageBox.Show("Stock Is Not available in Issue Stock");
                                    return;
                                }
                            }
                            else
                            {
                                NeedQty = Convert.ToDouble(txtQuantity.Text);
                                dt = BL.SelectToolProduction(TxtItemCode.Text, TxtWoNo.Text, "Part", TxtLocCode.Text);
                                if (dt.Rows.Count > 0)
                                {
                                    StkQty = Convert.ToDouble(dt.Rows[0]["Qty"].ToString());
                                }
                                if (StkQty < NeedQty)
                                {
                                    MessageBox.Show("Stock Is Not available in part Stock");
                                    return;
                                }

                            }
                        }
                    }

                }
                else
                {
                    StrAction = "Update";
                }

                if (TxtWoNo.Text == "")
                {
                    MessageBox.Show("Work Order should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtWoNo.Focus();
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
        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertCostCategory(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertCostCategory(StrFlagtype);
            }
        }

        private void InsertCostCategory(String Type)
        {
            if (Type == "Insert")
            {
                CodeGen();
            }



            String Chk = "";
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            string com = TxtLocCode.Text + TxtprodEntNo.Text + '/' + TxtAccyear.Text;
            string Item = TxtWoNo.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("ProductionNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("InternalWoNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("StkQty", typeof(string)));
            DtData.Columns.Add(new DataColumn("Qty", typeof(string)));
            DtData.Columns.Add(new DataColumn("Category", typeof(string)));

                   for (int i = 1; i < GrdStockDetails.Rows.Count; i++)
                    {
                        if (Convert.ToString(GrdStockDetails[i, 4]) == "True")
                        {
                            DRow = DtData.NewRow();
                            DRow["ProductionNo"] = Convert.ToString(com);
                            DRow["InternalWoNo"] = Convert.ToString(Item);
                            DRow["ItemCode"] = Convert.ToString(GrdStockDetails[i, 1]);
                            DRow["StkQty"] = Convert.ToString(GrdStockDetails[i, 3]);
                            DRow["Qty"] = Convert.ToString(GrdStockDetails[i, 5]);
                            DRow["Category"] = Convert.ToString(GrdStockDetails[i, 6]);
                            DtData.Rows.Add(DRow);
                            DtAllocate = DtData;
                        }
                    }


                   if (ChkAssembly.Checked == true)
                   {
                       Chk = "1";
                   }
                   else
                   {
                       Chk = "0";
                   }


            dt.Rows.Clear();

            dt = BL.InsertProduction(TxtLocCode.Text, TxtLocCode.Text + TxtprodEntNo.Text + '/' + TxtAccyear.Text, TxtProdDt.Text, TxtWoNo.Text,
                TxtMould.Text, TxtItemCode.Text, TxtOpcode.Text, txtQuantity.Text, TxtMachineCode.Text, TxtOperatorCode.Text, txtsdt.Text, txtfdt.Text, txtst.Text, txtft.Text, txtshr.Text
                , MdlAuto.StrUserName, TxtAccyear.Text, TxtprodEntNo.Text, Type, MdlAuto.SystemIP, DtAllocate, Chk, TxtItemName.Text,PndQty.Text);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Tool Maintenance", "Tool Production Entry");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                // FillGrid();
                CodeGen();
                TxtWoNo.Focus();
                
                GrdStockDetails.Rows.Count = 1;
                GrdStockDetails.Rows.Count = 2;

                //*****//
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        private void TxtItemCode_DoubleClick(object sender, EventArgs e)
        {
            if (ChkAssembly.Checked == false)
            {
                Callsearch("Operation");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolProduction");
                FrmV.ShowDialog(this);
            }
        }

        private void TxtItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (ChkAssembly.Checked == false)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Operation");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolProduction");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
        }

        private void TxtItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (ChkAssembly.Checked == false)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Operation");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolProduction");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
        }

        private void TxtELocationCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("PrdLocation");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolProduction");
            FrmV.ShowDialog(this);
        }

        private void TxtELocationCode_KeyDown(object sender, KeyEventArgs e)
        {
             int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("PrdLocation");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolProduction");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtELocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("PrdLocation");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolProduction");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void TxtSPrdNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("PrdNo");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolProduction");
            FrmV.ShowDialog(this);
        }

        private void TxtSPrdNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("PrdNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolProduction");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtSPrdNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("PrdNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolProduction");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void BtnGet_Click(object sender, EventArgs e)
        {
            GrdServiceMaster.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.SelectToolProduction(TxtELocationCode.Text, TxtSPrdNo.Text, "Get","");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdServiceMaster.Rows.Add();
                    GrdServiceMaster[i + 1, 1] = dt.Rows[i]["ProductionNo"].ToString();
                    GrdServiceMaster[i + 1, 2] = Convert.ToDateTime(dt.Rows[i]["ProductionDate"]).ToString("dd/MM/yyyy");
                    GrdServiceMaster[i + 1, 3] = dt.Rows[i]["LocationCode"].ToString();
                }
            }

            SW.SWRowHeaderNocomp(GrdServiceMaster);
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSPrdNo.Clear();
                TxtELocationCode.Clear();
                TxtELocationName.Clear();
                FillGrid();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }      
        }

        private void FillGrid()
        {
            GrdServiceMaster.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.SelectToolProduction("", TxtSPrdNo.Text, "Fill","");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdServiceMaster.Rows.Add();
                    GrdServiceMaster[i + 1, 1] = dt.Rows[i]["ProductionNo"].ToString();
                    GrdServiceMaster[i + 1, 2] = Convert.ToDateTime(dt.Rows[i]["ProductionDate"]).ToString("dd/MM/yyyy");
                    GrdServiceMaster[i + 1, 3] = dt.Rows[i]["LocationCode"].ToString();
                }
                SW.SWRowHeaderNoComp(GrdServiceMaster);
            }
        }

        private void GrdServiceMaster_Click(object sender, EventArgs e)
        {
            if (GrdServiceMaster.MouseRow > 0)
            {
                int selectedRow = GrdServiceMaster.Row;
                if (GrdServiceMaster.ColSel == 4)
                {

                    SW.SetFunctionalrights("Tool Maintenance", "Tool Production Entry");
                    StrAction = "Update";
                    
                    TxtprodEntNo.Text = Convert.ToString(GrdServiceMaster[selectedRow, 1]);
                    TxtProdDt.Text = Convert.ToString(GrdServiceMaster[selectedRow, 2]);

                    TxtLocCode.Text = Convert.ToString(GrdServiceMaster[selectedRow, 3]);
                    string sp = (Convert.ToString(GrdServiceMaster[selectedRow, 1]));
                    string[] sps;
                    sps = sp.Split("/".ToCharArray());
                    TxtprodEntNo.Text = sps[0].ToString().Substring(Convert.ToUInt16(TxtLocCode.Text.ToString().Length));
                    //TxtInternalWoNo.Text = Convert.ToString(GrdServiceMaster[selectedRow, 1]).Substring(sps[0].Length - 9, 9);
                    TxtAccyear.Text = sps[1];
                    DisplayHeaderTable(Convert.ToString(GrdServiceMaster[selectedRow, 1]));
                    SW.SWFormButtonStatus(this, "Update");
                    GrdServiceMaster.Col = 1;
                    TabToolPrd.SelectedTab = Add;
                }
                else if (GrdServiceMaster.ColSel == 5)
                {

                    SW.SetFunctionalrights("Tool Maintenance", "Tool Production Entry");
                    //if (MdlAuto.StrDelete == "0")
                    //{
                    //    MessageBox.Show("Delete not allowed", CompanyName);
                    //    return;
                    //}
                    DataTable DtInc = new DataTable();
                    DataTable DtMaxInc = new DataTable();

                   // DtInc = BL.PrdEntrySelect("IncNo", Convert.ToString(GrdType.CurrentRow.Cells["ProductionNo"].Value), "", "", "", "", "");
                    //DtMaxInc = BL.PrdEntrySelect("MaxIncNo", Convert.ToString(GrdType.CurrentRow.Cells["ProductionNo"].Value), "", "", SWOT_MFG.MdlAuto.StrAccYearNew, "", "");
                    DtInc = BL.SelectToolProduction("", Convert.ToString(GrdServiceMaster[selectedRow, 1]), "IncNo", "");
                    DtMaxInc = BL.SelectToolProduction("", Convert.ToString(GrdServiceMaster[selectedRow, 3]), "MaxIncNo", SWOT_MFG.MdlAuto.StrAccYearNew);
                    if (DtInc.Rows.Count > 0 && DtMaxInc.Rows.Count > 0)
                    {
                        string VarInc = DtInc.Rows[0]["IncNo"].ToString();
                        string VarIncMax = DtMaxInc.Rows[0]["IncNo"].ToString();

                        if (VarInc != VarIncMax)
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }
                    }

                    GrdServiceMaster.Col = 1;
                    //if (SW.ChkReverseData("This Service Code", "Tbl_ServicePODt", "ServiceCode", Convert.ToString(GrdServiceMaster[selectedRow, 1]), "", "", "Service PO"))
                    //{
                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        String StrDeleteErrorResult;
                        DataTable DeleteDtData = new DataTable();
                        DeleteDtData = BL.SelectToolProduction("", Convert.ToString(GrdServiceMaster[selectedRow, 1]), "Delete","");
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
                        SW.SWCntrlsClear(this);
                        SW.SWFormButtonStatus(this, "Save");

                        // AutoStateCode();                               
                    }
                    //}

                }
            }
        }

        private void TabToolPrd_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (TabToolPrd.SelectedTab.Text == "Edit")
            {
                FillGrid();
            }
            else
            {
                if (StrAction == "Cancel")
                {

                    // SW.SWCntrlsClear(this);

                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";

                    // CodeGen();
                }
            }
        }
        public void DisplayHeaderTable(string PoNo)
        {
            DataTable dt = new DataTable();
            dt = BL.SelectToolProduction("", PoNo, "Select","");
            if (dt.Rows.Count > 0)
            {
                

                TxtLocCode.Text = dt.Rows[0]["LocationCode"].ToString();
                TxtLocName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocCode.Text);        // dt.Rows[0]["SupCode"].ToString();
                TxtWoNo.Text = dt.Rows[0]["InternalWoNo"].ToString();
                TxtWoDate.Text = Convert.ToDateTime(SW.SWGet_Name("InternalWoDate", "Tbl_InternalWorkOrder", "InternalWono", TxtWoNo.Text)).ToString("dd/MM/yyyy");
                TxtAccyear.Text = dt.Rows[0]["Accyear"].ToString();
                TxtMould.Text = dt.Rows[0]["FgItemcode"].ToString();
                txtMouldName.Text = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", TxtMould.Text);
                TxtItemCode.Text = dt.Rows[0]["Itemcode"].ToString();
                TxtItemName.Text = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", TxtItemCode.Text);
                TxtOpcode.Text = dt.Rows[0]["Operation"].ToString();
                TxtOperationName.Text = SW.SWGet_Name("OperationName", "Tbl_Operation", "OperationCode", TxtOpcode.Text);
                TxtMachineCode.Text = dt.Rows[0]["Machine"].ToString();
                TxtMachineName.Text = SW.SWGet_Name("MachineName", "Tbl_MachineHd", "MachineCode", TxtMachineCode.Text);
                TxtOperatorCode.Text = dt.Rows[0]["Operator"].ToString();
                TxtOperatorName.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TxtOperatorCode.Text);
                txtsdt.Text = Convert.ToDateTime(dt.Rows[0]["StartDate"]).ToString("dd/MM/yyyy");
                txtfdt.Text = Convert.ToDateTime(dt.Rows[0]["FinalDate"]).ToString("dd/MM/yyyy");
                txtst.Text = dt.Rows[0]["Starttime"].ToString();
                txtft.Text = dt.Rows[0]["Endtime"].ToString();
                txtshr.Text = dt.Rows[0]["TotalTime"].ToString();
                PndQty.Text = Convert.ToString(dt.Rows[0]["PndQty"]);
                if (Convert.ToString(dt.Rows[0]["PndQty"]) == "")
                {
                    PndQty.Text = "0";
                }
                txtQuantity.Text = Convert.ToString(dt.Rows[0]["Quantity"]);           
            }

        }

        public void DisplayDt(string PoNo)
        {
             DataTable dt = new DataTable();
             dt = BL.SelectToolProduction("", PoNo, "SelectDt","");
            if (dt.Rows.Count > 0)
            {
                GrdStockDetails.Rows.Count = 1;
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdStockDetails.Rows.Add();
                    GrdStockDetails[i + 1, 1] = dt.Rows[i]["ItemCode"].ToString();
                    GrdStockDetails[i + 1, 2] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "Itemcode", dt.Rows[i]["ItemCode"].ToString());
                    GrdStockDetails[i + 1, 3] = dt.Rows[i]["IssueQty"].ToString();
                    GrdStockDetails[i + 1, 4] = true;
                    GrdStockDetails[i + 1, 5] = dt.Rows[i]["Qty"].ToString();
                    GrdStockDetails[i + 1, 6] = dt.Rows[i]["CategoryCode"].ToString();
                }
                SW.SWRowHeaderNoComp(GrdStockDetails);
            }

        }


        private void btCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("Tool Maintenance", "Tool Production Entry");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    FillGrid();
                    CodeGen();
                    TxtLocCode.Focus();
                    GrdStockDetails.Rows.Count = 1;
                    GrdStockDetails.Rows.Count = 2;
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

        private void txtQuantity_TextChanged(object sender, EventArgs e)
        {
            if (!string.IsNullOrEmpty(txtQuantity.Text) && !string.IsNullOrEmpty(PndQty.Text))
            {
                if (Convert.ToDouble(txtQuantity.Text) > Convert.ToDouble(PndQty.Text))
                {
                    MessageBox.Show(" Produced Quantity Greater than Pending Quantity");
                    txtQuantity.Text = "0.00";
                    return;
                }
            }
            if (!string.IsNullOrEmpty(txtQuantity.Text))
            {
                if (Convert.ToDouble(txtQuantity.Text) > 0)
                {
                    for (int i = 1; i < GrdStockDetails.Rows.Count; i++)
                    {
                        if (Convert.ToBoolean(GrdStockDetails[i, 4]) == true)
                        {
                            GrdStockDetails[i, 5] = txtQuantity.Text;
                        }
                    }
                    SW.SWRowHeaderNoComp(GrdStockDetails);
                }
            }

        }

        private void Add_Click(object sender, EventArgs e)
        {

        }

        private void GrdStockDetails_CellChecked(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
            if (!string.IsNullOrEmpty(txtQuantity.Text))
            {
                if (Convert.ToDouble(txtQuantity.Text) > 0)
                {
                    for (int i = 1; i < GrdStockDetails.Rows.Count; i++)
                    {
                        if (Convert.ToBoolean(GrdStockDetails[i, 4]) == true)
                        {
                            GrdStockDetails[i, 5] = txtQuantity.Text;
                        }
                        else
                        {
                            GrdStockDetails[i, 5] = "0.00";
                        }

                    }
                    SW.SWRowHeaderNoComp(GrdStockDetails);
                }
            }
            else
            {
                for (int i = 1; i < GrdStockDetails.Rows.Count; i++)
                {
                    if (Convert.ToBoolean(GrdStockDetails[i, 4]) == true)
                    {
                        GrdStockDetails[i, 5] = GrdStockDetails[i, 3];
                    }
                    else
                    {
                        GrdStockDetails[i, 5] = "0.00";
                    }


                }
                SW.SWRowHeaderNoComp(GrdStockDetails);
            }
        }

        private void TxtMould_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtItemCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtOpcode_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtMachineCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void ChkAssembly_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkAssembly.Checked == true)
            {
                if (TxtWoNo.Text != "")
                {
                    TxtItemName.Enabled = true;
                    TxtItemName.ReadOnly = false;
                    btnFlowprocess.Enabled = true;
                    DataTable Dt1 = new DataTable();
                    string sp = TxtWoNo.Text;
                    string[] sps;
                    sps = sp.Split("/".ToCharArray());
                    String S = sps[0].ToString();
                    String w = S.Substring(S.Length - 4, 4);
                    dt = BL.SelectToolProduction("", TxtWoNo.Text, "Code", "");
                    if (dt.Rows.Count > 0)
                    {
                        TxtItemCode.Text = 'W' + w + Convert.ToString(string.Format("{0:D3}", dt.Rows[0]["inc"]));
                    }
                    dt = BL.SelectToolProduction(TxtItemCode.Text, TxtWoNo.Text, "ShowAll", TxtLocCode.Text);
                    if (dt.Rows.Count > 0)
                    {
                        GrdStockDetails.Rows.Count = 1;
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdStockDetails.Rows.Add();
                            GrdStockDetails[i + 1, 1] = dt.Rows[i]["ItemCode"].ToString();
                            GrdStockDetails[i + 1, 2] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "Itemcode", dt.Rows[i]["ItemCode"].ToString());
                            GrdStockDetails[i + 1, 3] = dt.Rows[i]["IssueQty"].ToString();
                            if (dt.Rows[i]["CategoryCode"].ToString() == "Manfacturing")
                            {
                               // GrdStockDetails[i + 1, 4] = true;
                                GrdStockDetails[i + 1, 5] = "0.00";
                            }
                            else
                            {
                               // GrdStockDetails[i + 1, 4] = false;
                                GrdStockDetails[i + 1, 5] = "0.00";
                            }


                            GrdStockDetails[i + 1, 6] = dt.Rows[i]["CategoryCode"].ToString();
                            String Snew = "";
                            if (dt.Rows[i]["flag"].ToString() == "C")
                            {
                                Snew = "Completed";
                            }
                            else if (dt.Rows[i]["flag"].ToString() == "IC")
                            {
                                Snew = "Inprocess";
                            }
                            else if (dt.Rows[i]["flag"].ToString() == "PI")
                            {

                                Dt1 = BL.SelectToolProduction(dt.Rows[i]["ItemCode"].ToString(), TxtWoNo.Text, "ToolPnd", TxtLocCode.Text);
                                if (Dt1.Rows.Count > 0)
                                {
                                    Snew = "Inprocess";
                                }
                                else
                                {
                                    Snew = "Completed";
                                }

                            }

                            GrdStockDetails[i + 1, 7] = Snew;
                        }
                        SW.SWRowHeaderNoComp(GrdStockDetails);
                    }
                }
                else
                {
                    MessageBox.Show("Internal WorkOrder Should not Empty");
                    return;
                }

            }
            else
            {
                TxtItemName.Enabled = false;
                TxtItemName.ReadOnly = true;
                btnFlowprocess.Enabled = false;
               
            }
            
        }

        private void btnFlowprocess_Click(object sender, EventArgs e)
        {
            if (TxtWoNo.Text != "" && TxtItemCode.Text != "" && TxtItemName.Text != "")
            {
                String WoNo = TxtWoNo.Text;
                String Item = TxtItemCode.Text;
                string Itemname = TxtItemName.Text;
                FrmToolFlowProcess Work = new FrmToolFlowProcess(WoNo, Item, Itemname);
                Work.Dock = DockStyle.None;
                Work.Location = new Point(1, 0);
                Work.StartPosition = FormStartPosition.CenterParent;
                Work.ShowDialog();
                Work.BringToFront();
            }
        }

        private void GrdStockDetails_LeaveCell(object sender, EventArgs e)
        {
            for (int i = 0; i < GrdStockDetails.Rows.Count - 1; i++)
            {
                if (!string.IsNullOrEmpty(Convert.ToString(GrdStockDetails[i + 1, 3])) && !string.IsNullOrEmpty(Convert.ToString(GrdStockDetails[i + 1, 5])))
                {
                    if (Convert.ToDouble(GrdStockDetails[i + 1, 3]) < Convert.ToDouble(GrdStockDetails[i + 1, 5]))
                    {
                        MessageBox.Show("Qty should not be Greater than Stock Qty");
                        GrdStockDetails[i + 1, 5] = 0.00;
                        return;
                    }
                }
            }

        }

        private void GrdStockDetails_AfterEdit(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
            int SelectedRow=GrdStockDetails.Row;
            if (Convert.ToString(GrdStockDetails[SelectedRow, 4]) == "True")
            {
                GrdStockDetails.Cols[5].AllowEditing = true;
            }
            else
            {
                GrdStockDetails.Cols[5].AllowEditing = false;
            }
            for (int i = 0; i < GrdStockDetails.Rows.Count - 1; i++)
            {
                if (!string.IsNullOrEmpty(Convert.ToString(GrdStockDetails[i + 1, 3])) && !string.IsNullOrEmpty(Convert.ToString(GrdStockDetails[i + 1, 5])))
                {
                    if (Convert.ToDouble(GrdStockDetails[i + 1, 3]) < Convert.ToDouble(GrdStockDetails[i + 1, 5]))
                    {
                        MessageBox.Show("Qty should not be Greater than Stock Qty");
                        GrdStockDetails[i + 1, 5] = 0.00;
                        return;
                    }
                }
            }
        }

      
      
    }
}
