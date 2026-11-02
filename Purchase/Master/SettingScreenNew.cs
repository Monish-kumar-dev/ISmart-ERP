using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.OleDb;
using System.Data.SqlClient;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class SettingScreenNew : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        //String StrAction, ErrorResult;
        DataTable dt = new DataTable();
        String StrAction, StrErrorResult, TmpInc, Flag1;
        int IncNo;
        public SettingScreenNew()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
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

        private void SettingScreenNew_FormClosing(object sender, FormClosingEventArgs e)
        {
            e.Cancel = true;
            SW.SWCallSave(this, "EXIT");
            SW.SetFunctionalrights("Purchase", "SettingScreen");
            SW.SWFormButtonStatus(this, "Exit");
        }



        //private void InsertTable(string Type)
        //{
          
          
        //        string dChkRejectFlag;
        //        if (ChkSinglePo.Checked == true )
        //        {
                     
        //            dChkRejectFlag = "1";

        //        }
        //        else
        //        {
        //            dChkRejectFlag = "0";

        //        }
        //        DataTable DtInsert = new DataTable();
        //        DtInsert = BL.SettingScreen(dChkRejectFlag, Type, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")));
        //        ErrorResult = BL.checkErrorinDatatable(DtInsert);
        //        if (ErrorResult == "No Error" || ErrorResult == "No Records")
        //        {
        //            //MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
        //            SW.SetFunctionalrights("Purchase", "SettingScreen");
        //        }
             
        //}
        private void InsertGrade(String FlagType)
        {
            int Flag = 0;
            if (ChkFlag.Checked == true || ChkInvoice.Checked == true)
            {
                Flag = 1;
            }
            else
            {
                Flag = 0;
            }
            //int FlagNew = 0;
            //if (ChkFlag.Checked == true)
            //{
            //    Flag = 1;
            //}
            //else
            //{
            //    Flag = 0;
            //}

         

            dt.Rows.Clear();
            if (ChkFlag.Checked == true)
            {
                dt = BL.PurchaseSetting(FlagType, label2.Text, Flag, SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")));
            }
            else
            {
                dt = BL.PurchaseSetting(FlagType, label2.Text, Flag, SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")));
            }



            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                ChkFlag.Checked = true;

                Flag1 = SW.SWGet_Name("Flag", "Tbl_SettingScreen", "Type", label2.Text);
                if (Flag1 == "1")
                {
                    ChkFlag.Checked = true;
                }
                else
                {
                    ChkFlag.Checked = false;
                }
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }
        
     

        private void SettingScreenNew_Load(object sender, EventArgs e)
        {
            Flag1 = SW.SWGet_Name("Flag", "Tbl_SettingScreen", "Type", label2.Text);
            if (Flag1 == "1")
            {
                ChkFlag.Checked = true;
            }
            else
            {
                ChkFlag.Checked = false;
            }
        }


        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertGrade(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertGrade(StrFlagtype);
            }
        }

        private void BtnSave_Click(object sender, EventArgs e)
         {
            try
            {
                if (BtnSave.Text == "&Save")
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

        private void ChkFlag_CheckedChanged(object sender, EventArgs e)
        {

        }

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }

        private void checkBox1_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkInvoice.Checked == true)
            {
               
                ChkFlag.Visible = false;
                label2.Visible = false;
            }
        }
    }
}
        
    

