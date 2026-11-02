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
    public partial class FrmBlockMaster : Form
    {
        Blayer BL = new Blayer();
        SWOTCommonNew SW = new SWOTCommonNew();
        String StrAction, StrErrorResult;

        public FrmBlockMaster()
        {
            InitializeComponent();
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            LoadGrid();
        }

        private void LoadGrid()
        {
           
            //GrdBlock.Rows.Count = 1;
            DataTable DS = new DataTable();
            if (ChkBlock.Checked == true)
            {
                DS = BL.SelectBlockMaster(DS, 1, "Process");
                StrAction = "Update";
                SW.SWFormButtonStatus(this, "Update");
            }
            else
            {
                DS = BL.SelectBlockMaster(DS, 0, "Process");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
            }
             if (DS.Rows.Count > 0)
            {
                progressBar1.Visible = true;
                progressBar1.Minimum = 1;
                progressBar1.Value = 1;
                progressBar1.Step = 1;
               // GrdBlock.Rows.Count = 1;
                progressBar1.Maximum = DS.Rows.Count;

                if (DS.Rows.Count > 0)
                {

                    GrdBlock.DataSource = DS;
                    //for (int i = 0; i < DS.Rows.Count; i++)
                    //{
                    //    GrdBlock.Rows.Add();

                    //    GrdBlock[i + 1, 1] = DS.Rows[i]["CustomerCode"].ToString();
                    //    GrdBlock[i + 1, 2] = DS.Rows[i]["CustomerName"].ToString();
                    //    GrdBlock[i + 1, 3] = DS.Rows[i]["CustomerType"].ToString();
                    //    GrdBlock[i + 1, 4] = DS.Rows[i]["AreaName"].ToString();
                    //    GrdBlock[i + 1, 5] = DS.Rows[i]["DebitAmt"].ToString();
                    //    GrdBlock[i + 1, 6] = DS.Rows[i]["BalAmt"].ToString();
                    //    GrdBlock[i + 1, 7] = DS.Rows[i]["CreditDays"].ToString();
                    //    if (StrAction == "Update")
                    //    {
                    //        GrdBlock[i + 1, 8] = DS.Rows[i]["Checked"];
                    //    }
                    //    progressBar1.PerformStep();
                    //    Num();

                    //}
                    SW.SWRowHeaderNocomp(GrdBlock);
                    progressBar1.Visible = false;

                }
            }
        }

        private void Num()
        {
            int percent = (int)(((double)progressBar1.Value / (double)progressBar1.Maximum) * 100);
            progressBar1.CreateGraphics().DrawString(percent.ToString() + "%",
                                                     new Font("Bodoni MT", (float)10, FontStyle.Regular),
                                                     Brushes.Black,
                                                     new PointF(progressBar1.Width / 2 - 10, progressBar1.Height / 2 - 7));
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                progressBar1.Visible = true;
                progressBar1.Minimum = 1;
                progressBar1.Value = 1;
                progressBar1.Step = 1;
                DataTable DtInsert = new DataTable();
                DataTable DtData = new DataTable();
                DataTable DtAllocate = new DataTable();
                DataRow DRow = null;
                DtData.Columns.Add(new DataColumn("CustomerCode", typeof(String)));
                progressBar1.Maximum = GrdBlock.Rows.Count;
                for (int i = 1; i < GrdBlock.Rows.Count; i++)
                {
                    if (Convert.ToBoolean(GrdBlock[i, 8]) == true)
                    {
                        DRow = DtData.NewRow();
                        DRow["CustomerCode"] = Convert.ToString(GrdBlock[i, 1]);
                        DtData.Rows.Add(DRow);
                        DtAllocate = DtData;
                    }
                    progressBar1.PerformStep();
                    Num();
                }
                progressBar1.Visible = false;

                if (BtnSubmit.Text == "&Submit")
                {
                    if (DtAllocate.Rows.Count > 0)
                    {
                        StrAction = "Save";
                        Save();
                    }
                    else
                    {
                        MessageBox.Show("Select One Approval");
                    }

                }
                else
                {
                    StrAction = "Update";
                    Save();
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
        public void Save()
        {
            if (SW.ValidateForm(this))
            {
                if (StrAction == "Update")
                {
                    //if (ChkLinqUpdate() == false)
                    //{
                    //    return;
                    //}
                }
                if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    ChangeRecord(StrAction);
                }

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

        private void InsertTable(String Type)
        {
            DataTable dt = new DataTable();
            if (StrAction == "Save")
            {
                //if (ChkInnerQtyLinqStock() == false)
                //{
                //    return;
                //}
            }
            progressBar1.Visible = true;
            progressBar1.Minimum = 1;
            progressBar1.Value = 1;
            progressBar1.Step = 1;
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("CustomerCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("Status1", typeof(String)));
            DtData.Columns.Add(new DataColumn("Type", typeof(String)));
            progressBar1.Maximum = GrdBlock.Rows.Count;
            if (StrAction == "Save")
            {
                for (int i = 1; i < GrdBlock.Rows.Count; i++)
                {
                    if (Convert.ToBoolean(GrdBlock[i, 8]) == true)
                    {
                        DRow = DtData.NewRow();
                        DRow["CustomerCode"] = Convert.ToString(GrdBlock[i, 1]);
                        DRow["Status1"] = Convert.ToInt16(GrdBlock[i, 8]);
                        DRow["Type"] = GrdBlock[i, 3].ToString();
                        DtData.Rows.Add(DRow);
                        DtAllocate = DtData;
                    }
                    progressBar1.PerformStep();
                    Num();
                }
            }
            else if (StrAction == "Update")
            {
                for (int i = 1; i < GrdBlock.Rows.Count; i++)
                {
                    DRow = DtData.NewRow();
                    DRow["CustomerCode"] = Convert.ToString(GrdBlock[i, 1]);
                    DRow["Status1"] = Convert.ToInt16(GrdBlock[i, 8]);
                    DRow["Type"] = GrdBlock[i, 3].ToString();
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                    progressBar1.PerformStep();
                    Num();
                }
            }

            progressBar1.Visible = false;
            dt = BL.SelectBlockMaster(DtAllocate,0,Type);
            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Marketing", "Block Master");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                BtnSubmit.Text = "&Submit";
                LoadGrid();
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                SW.SetFunctionalrights("Marketing", "Block Master");
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                ChkBlock.Checked = false;
                LoadGrid();
            }
        }

        private void ChkBlock_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkBlock.Checked == true)
            {

            }
            else
            {

            }
        }

        private void FrmBlockMaster_FormClosing(object sender, FormClosingEventArgs e)
        {
            SW.SetFunctionalrights("Marketing", "Block Master");
            e.Cancel = true;
            SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");
        }

        private void FrmBlockMaster_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmBlockMaster_Load(object sender, EventArgs e)
        {
            progressBar1.Visible = false;
            SW.SetFunctionalrights("Marketing", "Block Master");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            LoadGrid();
        }
    }
}
