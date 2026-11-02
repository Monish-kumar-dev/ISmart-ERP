using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;

namespace SWOT_MFG
{
    public partial class FrmSettingScreen : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        DataTable dt = new DataTable();
        public FrmSettingScreen()
        {
            InitializeComponent();
        }

        private void FrmSettingScreen_Load(object sender, EventArgs e)
        {
            LoadData();
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            BtnSubmit.Text = "&Save";
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Save")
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
                InsertTable(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertTable(StrFlagtype);
            }
        }
        public void LoadData()
        {
            DataTable dt = new DataTable();
            dt = BL.SettingData("fill", "", "", "", "","","","");
            if (dt.Rows.Count > 0)
            {
                CmbBudget.Text = dt.Rows[0]["Budget"].ToString();
                CmbAccSerialNo.Text = dt.Rows[0]["AccSerialNo"].ToString();
                CmbAccApplicable.Text = dt.Rows[0]["AccApplicable"].ToString();
                CmbLedgerMap.Text = dt.Rows[0]["LedgerMapApplicaple"].ToString();
            }

        }
        private void InsertTable(String StrFlagtype)
        {
            dt = BL.SettingData("Insert", CmbBudget.Text, CmbAccSerialNo.Text, CmbAccApplicable.Text, MdlAuto.StrUserName, CmbLedgerMap.Text,"","");

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Admin", "Setting Screen");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                CmbAccApplicable.SelectedIndex = -1;
                CmbAccSerialNo.SelectedIndex = -1;
                CmbBudget.SelectedIndex = -1;
                LoadData();
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            CmbAccApplicable.SelectedIndex = -1;
            CmbAccSerialNo.SelectedIndex = -1;
            CmbBudget.SelectedIndex = -1;
            LoadData();
        }
    }
}
