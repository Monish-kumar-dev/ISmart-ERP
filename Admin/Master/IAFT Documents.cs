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
    public partial class IAFTDocuments : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        DataTable dt = new DataTable();
        public IAFTDocuments()
        {
            InitializeComponent();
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
                if (textBox1.Text == "")
                {
                    MessageBox.Show("Screen No should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    textBox1.Focus();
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
                InsertIAFT(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertIAFT(StrFlagtype);
            }
        }

        private void InsertIAFT(String Type)
        {

            dt = BL.IAFTMaster(textBox1.Text, textBox2.Text, SWOT_MFG.MdlAuto.StrUserName,
                (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), Type, textBox3.Text);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Admin", "IAFT Documents");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                textBox1.Focus();
                FillGrid();
                AutoCompelete();
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }
        public void AutoCompelete()
        {
            dt = BL.SelectIAFTMaster("", "AutoCompUomName");
            SW.SWSetAutoCompleteTextBox(textBox1, dt);
        }

        private void FillGrid()
        {
            GrdIAFT.Rows.Clear();
            dt = BL.SelectIAFTMaster("", "FillGrid");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdIAFT.Rows.Add();
                    GrdIAFT.Rows[i].Cells[0].Value = dt.Rows[i]["ScreenNo"].ToString();
                    GrdIAFT.Rows[i].Cells[1].Value = dt.Rows[i]["ScreenName"].ToString();
                }
            }
        }
      
        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "ScreenNo":
                    SW.SWComSearch("select distinct ScreenNo,ScreenName from Tbl_IAFT", "ScreenNo", "ScreenNo", "ScreenName", this, "", "Screen No", "Screen Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "Location":
                    SW.SWComSearch("select distinct LocationCode,LocationName from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "ScreenNo":
                    textBox8.Text = FrmView.listvar;
                    textBox6.Text = FrmView.ListSubVar;
                    break;
                    break;
                case "Location":
                    textBox3.Text = FrmView.listvar;
                    textBox5.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", FrmView.listvar);
                    break;
            }
        }
        private void textBox3_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "IAFTDocuments");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void textBox3_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "IAFTDocuments");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void textBox3_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "IAFTDocuments");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void textBox8_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("ScreenNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "IAFTDocuments");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void textBox8_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ScreenNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "IAFTDocuments");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void textBox8_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("ScreenNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "IAFTDocuments");
                    FrmV.Show(this);
                }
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
                    SW.SetFunctionalrights("Admin", "IAFT Documents");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    textBox1.Focus();
                    AutoCompelete();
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

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                textBox8.Clear();
                textBox6.Clear();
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

        private void GrdIAFT_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdIAFT);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdIAFT_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {

            try
            {
                SW.SWRowHeaderNo(GrdIAFT);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdIAFT_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdIAFT.CurrentRow.Cells[0].Value) != "")
                {
                    SW.SetFunctionalrights("Admin", "IAFT Documents");
                    if (GrdIAFT.CurrentCell.ColumnIndex == 2)
                    {
                        StrAction = "Update";
                         DataTable dt = new DataTable();
                         dt = BL.SelectIAFTMaster(Convert.ToString(GrdIAFT.CurrentRow.Cells[0].Value), "SelectHD");
                         if (dt.Rows.Count > 0)
                         {
                             textBox1.Text = dt.Rows[0]["ScreenNo"].ToString();
                             textBox2.Text = dt.Rows[0]["ScreenName"].ToString();
                             textBox3.Text = dt.Rows[0]["LocationCode"].ToString();
                             textBox5.Text = SW.SWGet_Name("LocationName", "tbl_location", "LocationCode", dt.Rows[0]["LocationCode"].ToString());
                         }
                        SW.SWFormButtonStatus(this, "Update");
                        textBox2.Focus();
                    }

                    else if (GrdIAFT.CurrentCell.ColumnIndex == 3)
                    {
                        SW.SetFunctionalrights("Admin", "IAFT Documents");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                       
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.SelectIAFTMaster(Convert.ToString(GrdIAFT.CurrentRow.Cells[0].Value), "Delete");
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
                                FillGrid();
                                AutoCompelete();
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

        private void IAFTDocuments_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdIAFT);
                SW.SWRowHeaderNo(GrdIAFT);
                SW.SetFunctionalrights("Admin", "IAFT Documents");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                textBox1.Focus();
                FillGrid();
                AutoCompelete();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void textBox8_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (textBox8.Text != "")
                {
                    dt = BL.SelectIAFTMaster(textBox8.Text, "TextChanged");
                    if (dt.Rows.Count > 0)
                    {
                        GrdIAFT.Rows.Clear();
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdIAFT.Rows.Add();
                            GrdIAFT.Rows[i].Cells[0].Value = dt.Rows[i]["ScreenNo"].ToString();
                            GrdIAFT.Rows[i].Cells[1].Value = dt.Rows[i]["ScreenName"].ToString();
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

        private void textBox5_TextChanged(object sender, EventArgs e)
        {

        }
    }
}
