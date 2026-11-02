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
    public partial class frmModel : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        DataTable dt = new DataTable();
        public frmModel()
        {
            InitializeComponent();
        }

       

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }

        private void Model_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWRowHeaderNoComp(c1FlexGrid1);
                SW.SetFunctionalrights("Marketing", "Model");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                txtModelName.Focus();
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

        private void btnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (btnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                }
                else
                {
                    StrAction = "Update";
                }
                if (btnSubmit.Text == "")
                {
                    MessageBox.Show("Model Name should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    txtModelName.Focus();
                }
                else
                {
                    //if (SW.ChkReverseData("This Uom", "Model1", "UOM", Convert.ToString(txtModelName.Text), "", "", "Item Master"))
                    //{
                        if (SW.ValidateForm(this))
                        {
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                            }
                        }
                   // }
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
                InsertUOM(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertUOM(StrFlagtype);
            }
        }
        private void InsertUOM(String Type)
        
        {

            dt = BL.Model(txtModelName.Text, SWOT_MFG.MdlAuto.StrUserName,
                (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), Type,TxtID.Text);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Marketing", "Model");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                txtModelName.Focus();
                FillGrid();
              
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        private void FillGrid()
        {
            c1FlexGrid1.Rows.Count=1;
            dt = BL.Model1("", "FillGrid");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    c1FlexGrid1.Rows.Add();
                    c1FlexGrid1[i + 1, 1] = dt.Rows[i]["ModelName"];
                    c1FlexGrid1[i + 1, 2] = dt.Rows[i]["ID"];
                   
                }
            }
            SW.SWRowHeaderNoComp(c1FlexGrid1);
        }
        public void DisplayHeaderTable(String ModelName, String Type)
        {

            DataTable dt = new DataTable();

            dt = BL.Model1(ModelName, Type);
            if (dt.Rows.Count > 0)
            {
                txtModelName.Text = dt.Rows[0]["ModelName"].ToString();
                TxtID.Text = dt.Rows[0]["ID"].ToString();
             
            }

        }
        private void btnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("Marketing", "Model");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    txtModelName.Focus();
                  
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

        private void btnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                txtModelName1.Clear();
                FillGrid();
                SW.SWRowHeaderNoComp(c1FlexGrid1);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtModelName1_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (txtModelName1.Text != "")
                {
                    dt = BL.Model1(txtModelName1.Text, "TextChanged");
                    if (dt.Rows.Count > 0)
                    {
                        c1FlexGrid1.Rows.Count=1;
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            c1FlexGrid1.Rows.Add();
                            c1FlexGrid1[i+1,1] = dt.Rows[i]["ModelName"];
                            c1FlexGrid1[i + 1, 2] = dt.Rows[i]["id"];
                            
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

        private void c1FlexGrid1_MouseClick(object sender, MouseEventArgs e)
        {
            if (c1FlexGrid1.MouseRow > 0)
            {
                int selectedrow = c1FlexGrid1.Row;
                if (selectedrow >= 1)
                {
                    if (Convert.ToString(c1FlexGrid1[selectedrow, 1]) != "")
                    {
                        if (c1FlexGrid1.ColSel == 3)
                        {

                            SW.SetFunctionalrights("Marketing", "Model");
                            StrAction = "Update";
                            DisplayHeaderTable(Convert.ToString(c1FlexGrid1[selectedrow, 1]), "SelectBB");


                            if (txtModelName.Text != "")
                            {

                                SW.SWFormButtonStatus(this, "Update");
                                txtModelName.Focus();
                                c1FlexGrid1.Col = 1;

                            }
                            btnSubmit.Text = "&Update";
                        }
                        else if (c1FlexGrid1.ColSel == 4)
                        {
                            SW.SetFunctionalrights("Marketing", "Model");
                            if (MdlAuto.StrDelete == "0")
                            {
                                MessageBox.Show("Delete not allowed", CompanyName);
                                return;
                            }
                            c1FlexGrid1.Col = 1;
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.Model1(Convert.ToString(c1FlexGrid1[selectedrow, 1]),"Delete");
                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                if (StrDeleteErrorResult == "547")
                                {
                                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                }

                                else if (StrDeleteErrorResult == "No Error")
                                {
                                    //MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    //txtModelName.Clear();
                                    //FillGrid();
                                    //SW.SWCntrlsClear(this);
                                    //StrAction = "Save";
                                    //SW.SWFormButtonStatus(this, "Save");
                                    //txtModelName.Focus();
                                    //c1FlexGrid1.Rows.Count = 1;
                                    //SW.SWCntrlsClear(this);
                                    //StrAction = "Save";
                                    //SW.SWFormButtonStatus(this, "Save");
                                    MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                                    FillGrid();

                                }
                                else
                                {
                                    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                }
                            }
                        }
                    }
                }


            }

        }
        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "UOMMaster":
                    SW.SWComSearch("select distinct ModelName from Model1", "UOMMaster", "ModelName", "", this, "", "Model Name", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "UOMMaster":
                    txtModelName1.Text = FrmView.listvar;
                    break;
            }
        }


        private void c1FlexGrid1_Click(object sender, EventArgs e)
        {

        }

        private void txtModelName1_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("UOMMaster");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ModelMaster");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtModelName1_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("UOMMaster");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ModelMaster");
                        FrmV.ShowDialog(this);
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
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
    }
}
