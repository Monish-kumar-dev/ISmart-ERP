using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class CertificationList : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        SWOTCommon SW1 = new SWOTCommon();
        String StrAction, ErrorResult;
        Blayer BL = new Blayer();
        DataTable DtData = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        DataSet dt = new DataSet();
        DataRow DRow;
        public CertificationList()
        {
            InitializeComponent();
        }

        

        public void ChangeRecord(String StrAction)
        {
            try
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
                else if (StrAction == "Delete")
                {
                    StrFlagtype = "Delete";
                    InsertTable(StrFlagtype);
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void InsertTable(String Type)
        {

            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("Type", typeof(string)));
            DtData.Columns.Add(new DataColumn("Description", typeof(string)));
            DtData.Columns.Add(new DataColumn("Operation", typeof(string)));
            for (int i = 0; i < FlexGrdStudentDetails.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["Type"] = CmbType.Text;
                DRow["Description"] = Convert.ToString(FlexGrdStudentDetails[i + 1, 1]);
                DRow["Operation"] = Convert.ToString(FlexGrdStudentDetails[i + 1, 2]);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;

            }
            DtInsert = BL.CertificationList(CmbType.Text,DtAllocate);
            
                if (BtnSubmit.Text == "&Submit")
                {
                   MessageBox.Show(" Successfully Saved");
                }

            SW.SetFunctionalrights("Marketing", "Certification");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            CmbType.SelectedIndex = -1;
            DtData.Rows.Clear();
            //FlexGrdStudentDetails.Rows.Count = 1;
            CmbType.Focus();
            
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Operation":
                        String Str = "Select OperationCode,OperationName from Tbl_operation  where ChkQc='1'";
                        SW1.SWComSearch(Str, "Operation", "OperationCode", "OperationName", this, "where", "Operation Code", "Operation Name", "Desc", "", " ", "", " ", "", "", "", "", "", "", "", 0, "");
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
                    case "Operation":
                        FlexGrdStudentDetails[FlexGrdStudentDetails.RowSel, 2] = FrmView.listvar;
                        break;

                    //case "Employee":
                    //    txtReqBy.Text = FrmView.ListSubVar;
                    //    txtAppvBy.Focus();
                    //    break;

                    //case "JobInitiation":
                    //    TxtJobInitNo.Text = FrmView.listvar.Substring(Convert.ToUInt16(TxtLocationCode.Text.Length));
                    //    TxtJobIniDate.Text = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                    //    JobInitFillGrid(FrmView.listvar);
                    //    GridMatReq.Focus();
                    //    break;

                    //case "Location":
                    //    TxtLocationCode.Text = FrmView.listvar;
                    //    TxtLocationName.Text = FrmView.ListSubVar;
                    //    break;

                    //case "SLocation":
                    //    TxtSLocCode.Text = FrmView.listvar;
                    //    TxtSLocName.Text = FrmView.ListSubVar;
                    //    break;

                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbType.Text == "Testing")
            {
                FlexGrdStudentDetails.Cols[2].Visible = true;
                FlexGrdStudentDetails.Rows.Count = 1;
                DataTable dt = new DataTable();
                dt = BL.CertificationList(CmbType.Text, "description");
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        FlexGrdStudentDetails.Rows.Add();
                        FlexGrdStudentDetails[i + 1, 1] = dt.Rows[i]["Description"].ToString();
                        FlexGrdStudentDetails[i + 1, 2] = dt.Rows[i]["Operation"].ToString();
                    }
                }
                else
                {
                    FlexGrdStudentDetails.Rows.Count = 1;
                    FlexGrdStudentDetails.Rows.Count = 2;

                }
                SW.SWRowHeaderNocomp(FlexGrdStudentDetails);
            }
            else
            {
                FlexGrdStudentDetails.Cols[2].Visible = false;
                FlexGrdStudentDetails.Rows.Count = 1;
                DataTable dt = new DataTable();
                dt = BL.CertificationList(CmbType.Text, "description");
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        FlexGrdStudentDetails.Rows.Add();
                        FlexGrdStudentDetails[i + 1, 1] = dt.Rows[i]["Description"].ToString();
                    }
                }
                else
                {
                    FlexGrdStudentDetails.Rows.Count = 1;
                    FlexGrdStudentDetails.Rows.Count = 2;

                }
                SW.SWRowHeaderNocomp(FlexGrdStudentDetails);
            }
        }

        private void FlexGrdStudentDetails_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (FlexGrdStudentDetails.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlexGrdStudentDetails);
                    SW.SWRowHeaderNocomp(FlexGrdStudentDetails);
                }
                
                    if (FlexGrdStudentDetails.ColSel == 2)
                    {
                        Callsearch("Operation");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CertificationList");
                        FrmV.ShowDialog(this);
                    }
            }
            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(FlexGrdStudentDetails);
                SW.SWRowHeaderNocomp(FlexGrdStudentDetails);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlexGrdStudentDetails, FlexGrdStudentDetails.Cols.Count, 13);
            }
            SW.SWRowHeaderNocomp(FlexGrdStudentDetails);
            
        }

        private void BtnSubmit_Click_1(object sender, EventArgs e)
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


                if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    ChangeRecord(StrAction);
                    if (BtnSubmit.Text == "&Update")
                    {
                        CmbType.Enabled = false;
                    }
                    else
                    {
                        CmbType.Enabled = true;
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

        private void BtnCancel_Click_1(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Marketing", "Certification");
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                DtData.Rows.Clear();
                CmbType.SelectedIndex = -1;
                FlexGrdStudentDetails.Rows.Count = 1;

            }

            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FlexGrdStudentDetails_EnterCell(object sender, EventArgs e)
        {
           
        }

        private void CertificationList_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Marketing", "Certification");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
        }

        private void FlexGrdStudentDetails_DoubleClick(object sender, EventArgs e)
        {
                        if (FlexGrdStudentDetails.ColSel == 2)
                        {
                            Callsearch("Operation");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CertificationList");
                            FrmV.Show(this);
                        }
        }

        private void FlexGrdStudentDetails_KeyPress(object sender, KeyPressEventArgs e)
        {
                  if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                        {
                            if (FlexGrdStudentDetails.ColSel == 2)
                            {
                                Callsearch("Operation");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CertificationList");
                                FrmV.Show(this);
                            }
          }
        }
        



    }
}
