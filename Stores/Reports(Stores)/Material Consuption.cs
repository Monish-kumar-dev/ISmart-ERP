using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using C1.Win.C1FlexGrid;

using System.Drawing.Printing;
using System.Windows.Forms;

namespace SWOT_MFG
{
    public partial class FrmMaterial_Consuption : Form
    {

        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        public FrmMaterial_Consuption()
        {
            InitializeComponent();
        }

        private void TxtLocCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbType.Text != "")
                {

                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Material_Consuption");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Select the Report Type");
                }
            }
            catch (Exception ex)
            {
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
                        TxtLocCode.Text = FrmView.listvar;
                        TxtLocName.Text = FrmView.ListSubVar;
                        break;

                    case "JobCard":
                        TxtJobcardNo.Text = FrmView.listvar;
                        break;


                    case "PartNo":

                        TxtPartNo.Text = FrmView.listvar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
    



        private void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {

                case "Location":
                    SW.SWComSearch("select distinct a.LocationCode,a.LocationName from Tbl_Location a,UserLocation b where a.LocationCode=b.LocationCode and b.UserName='" + MdlAuto.StrUserName + "'", "Location", "a.LocationCode", "a.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;



                case "JobCard":
                  
                            {
                                string str1 = "";

                                str1 = ("select distinct a.JobCardNo, a.JobCardDate,b.ItemCode,b.ItemName,b.CustomerPartNo from TBL_JOBCARD a , tbl_itemhd b where a.ItemCode=b.ItemCode and a.JobCardDate Between  Convert(datetime,'" + txtfrom.Text + "',103) and Convert(datetime,'" + txtto.Text + "',103)");

                                if (TxtLocCode.Text != " ")
                                {
                                    str1 = str1 + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                                }
                                //if (TxtJobcardNo.Text != "")
                                //{
                                //    str1 = str1 + "and" + " " + "a.JobCardNo=" + "'" + TxtJobcardNo.Text + "'";
                                //}
                                if (TxtPartNo.Text != "")
                                {
                                    str1 = str1 + "and" + " " + "b.ItemCode=" + "'" + TxtPartNo.Text + "'";
                                }
                                //SW.SWComSearch(str1, "JobCard", "a.JobCardNo", "a.JobCardDate", " b.ItemCode", " b.ItemName", " b.CustomerPartNo", this, "where", "Jobcardno", "JobcardDate", "Desc", "", "", "", "", "", "", "", "", 0, "");

                                SW.SWComSearch(str1, "JobCard", "a.JobCardNo", "a.JobCardDate", this, "where", "JobCard NO", "JobCard Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                break;
                            }
                case "PartNo":
                            {
                                string str1 = "";

                                str1 = ("select distinct b.ItemCode,b.ItemName,b.CustomerPartNo from TBL_JOBCARD a , tbl_itemhd b where a.ItemCode=b.ItemCode and a.JobCardDate Between  Convert(datetime,'" + txtfrom.Text + "',103) and Convert(datetime,'" + txtto.Text + "',103)");

                                if (TxtLocCode.Text != " ")
                                {
                                    str1 = str1 + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                                }
                                if (TxtJobcardNo.Text != "")
                                {
                                    str1 = str1 + "and" + " " + "a.JobCardNo=" + "'" + TxtJobcardNo.Text + "'";
                                }
                                //if (TxtPartNo.Text != "")
                                //{
                                //    str1 = str1 + "and" + " " + "b.ItemCode=" + "'" + TxtPartNo.Text + "'";
                                //}
                                SW.SWComSearch(str1, "PartNo", "ItemCode", "ItemName", this, "where", "Part No", "Part Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                break;
                            }
                    
          


            }




        }

        private void TxtLocCode_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp4.Visible = true;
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
                if (CmbType.Text != "")
                {

                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Material_Consuption");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                else
                {
                    MessageBox.Show("Select the Report Type");
                }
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
                if (CmbType.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Material_Consuption");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }

                else
                {
                    MessageBox.Show("Select the Report Type");
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp4.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdMaterialConsuptionRpt_Click(object sender, EventArgs e)
        {

        }

        private void TxtLocName_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtJobcardNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbType.Text != "")
                {
                    if (TxtLocCode.Text != "")
                    {
                        Callsearch("JobCard");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Material_Consuption");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        MessageBox.Show("Location Code should not be empty");
                        return;
                    }

                }
                else
                {
                    MessageBox.Show("Please Select any one Type");
                    return;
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

        private void TxtJobcardNo_Enter(object sender, EventArgs e)
        {
            try
            {
                if (CmbType.Text != "")
                {

                    LblHp5.Visible = true;
                }
                else
                {
                    MessageBox.Show("Please Select any one Type");
                    return;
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

        private void TxtJobcardNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbType.Text != "")
                {
                    if (TxtLocCode.Text != "")
                    {
                        if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                        {
                            int keyCode = (int)Keys.F1;
                            if ((int)e.KeyCode == keyCode)
                            {
                                Callsearch("JobCard");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Material_Consuption");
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
                    else
                    {

                        MessageBox.Show("Location Code should not be empty");
                        return;
                    }
                }
                else
                {
                    MessageBox.Show("Please Select any one Type");
                    return;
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

        private void TxtJobcardNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbType.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("JobCard");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Material_Consuption");
                        FrmV.ShowDialog(this);
                        e.Handled = true;

                    }
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Please Select any one Type");
                    return;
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

        private void TxtJobcardNo_Leave(object sender, EventArgs e)
        {
            try
            {
                //if (CmbGrnType.Text != "")
                //{
                LblHp5.Visible = false;
                // }
                //else
                //{
                //    MessageBox.Show("Please Select any one Type");
                //    return;
                //}
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbType_SelectedIndexChanged(object sender, EventArgs e)
        {
            SW.AccyearValidation(txtfrom, txtto, DTP1, dateTimePicker2);
            c1FlexGrid1.DataSource = null;
            c1FlexGrid1.Rows.Count = 1;
            TxtLocCode.Clear();
            TxtJobcardNo.Clear();
            TxtLocName.Clear();
            TxtPartNo.Clear();

        }
        private void TxtPartNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbType.Text != "")
                {
                    Callsearch("PartNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Material_Consuption");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Select the Report Type");
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartNo_Enter(object sender, EventArgs e)
        {

            try
            {
                LblHp5.Visible = true;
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
                if (CmbType.Text != "")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("PartNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Material_Consuption");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        TxtPartNo.Clear();
                       

                    }
                }
                else
                {
                    MessageBox.Show("Select the Report Type");
                }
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
                if (CmbType.Text != "")
                {

                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("GRN");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Material_Consuption");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    TxtPartNo.Clear();
              
                }
                else
                {
                    MessageBox.Show("Select the Report Type");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartNo_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp5.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtfrom_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(txtfrom, LblSDate, 0);
                if (txtfrom.Text != "")
                {
                    if (txtfrom.Text.Length < 10)
                    {
                        SW.IsDate(txtfrom.Text);
                        txtfrom.Clear();
                        txtfrom.Focus();
                    }
                    else
                    {
                        if (txtto.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(txtto.Text), Convert.ToDateTime(txtfrom.Text), "To Date") == false)
                            {
                                txtfrom.Text = "";
                                txtfrom.Focus();
                            }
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

        private void txtfrom_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, txtfrom);
                        e.Handled = true;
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtfrom_Leave(object sender, EventArgs e)
        {
            try
            {
                LblSDate.Visible = false;
                if (txtfrom.Text != "")
                {
                    if (txtfrom.Text.Length < 10)
                    {
                        SW.IsDate(txtfrom.Text);
                        txtfrom.Clear();
                        txtfrom.Focus();
                    }
                    else
                    {
                        if (txtto.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(txtto.Text), Convert.ToDateTime(txtfrom.Text), "To Date") == false)
                            {
                                txtfrom.Text = "";
                                txtfrom.Focus();
                            }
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

        private void btnRefresh_Click(object sender, EventArgs e)
        {
            //SW.SWCntrlsClear(this);
            TxtLocCode.Clear();
            TxtLocName.Clear();
            TxtJobcardNo.Clear();
            TxtPartNo.Clear();
            CmbType.SelectedIndex = -1;
            // GrdGrnSumm.Cols.Count = 7;
            //   GrdGrnSumm.Rows.Count = 0;
            c1FlexGrid1.Rows.Count = 1;
            txtfrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            txtto.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(txtto.Text).ToString("MM/dd/yyyy")) == false)
            {
                txtto.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
            //GrdGrnSumm.Rows.Count = 1; 
            if (TxtLocCode.Text == "")
            {
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);
            }
        }

        private void BtnExcelExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                c1FlexGrid1.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {

            if (TxtLocCode.Text != "")
                {
                    if (CmbType.Text == "Jobcard Wise")
                    {
                        load();
                    }
                    else if (CmbType.Text == "Part Wise")
                    {
                        LoadWIP();
                    }
                   
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
        }



        private void load()
       {

            if (CmbType.Text != "")
            {


                if (CmbType.Text == "Jobcard Wise")
                {
                    c1FlexGrid1.Cols.Count = 14;
                    c1FlexGrid1.Rows.Count = 1;
                    c1FlexGrid1[0, 1] = "JobCardNo";
                    c1FlexGrid1[0, 2] = "JobCard Date";
                    c1FlexGrid1[0, 3] = "PartCode";
                    c1FlexGrid1[0, 4] = "PartName";
                    c1FlexGrid1[0, 5] = "Customer Part No";
                    c1FlexGrid1[0, 6] = "MaterialRequest Qty";
                    c1FlexGrid1[0, 7] = "MaterialIssue Qty";
                    c1FlexGrid1[0, 8] = "Excepted";
                    c1FlexGrid1[0, 9] = "Produced Qty";
                    c1FlexGrid1[0, 10] = "Accepted Qty";
                    c1FlexGrid1[0, 11] = "Rejected Qty";
                    c1FlexGrid1[0, 12] = "WIP";
                    c1FlexGrid1[0, 13] = "Material Production Pending";


                    DataTable DtDatas1 = new DataTable();


                    DtDatas1 = BL.MaterialConsuptionSelect(TxtLocCode.Text, TxtJobcardNo.Text, TxtPartNo.Text, txtfrom.Text, txtto.Text, MdlAuto.StrAccYearNew, "SelectProcessJobcardWise");

                    if (DtDatas1.Rows.Count > 0)
                    {

                        c1FlexGrid1.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                        //c1FlexGrid1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, c1FlexGrid1.Rows.Count - 1,, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);

                        if (CmbType.Text == "Jobcard Wise")
                        {
                            for (int i = 0; i < DtDatas1.Rows.Count; i++)
                            //{
                            //if (Convert.ToDouble(DtDatas1.Rows[i - 1]["Produced Qty"]) > 0)
                            {
                                if (SW.SWFlexGridCheckReapted(c1FlexGrid1, DtDatas1.Rows[i]["JobCardNo"].ToString(), 1))
                                {
                                    c1FlexGrid1.Rows.Add();
                                    c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 1] = DtDatas1.Rows[i]["JobCardNo"].ToString();
                                    // c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 2] = DtDatas1.Rows[i - 1]["JobCard Date"].ToString();
                                    c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 2] = Convert.ToDateTime(SW.SWGet_Name("JobCardDate", "Tbl_JobCard", "JobCardNo", DtDatas1.Rows[i]["JobCardNo"].ToString())).ToString("dd/MM/yyyy");
                                    c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 3] = DtDatas1.Rows[i]["PartCode"].ToString();
                                    c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 4] = DtDatas1.Rows[i]["PartName"].ToString();
                                    c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 5] = DtDatas1.Rows[i]["CustomerPartNo"].ToString();

                                    c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 6] = DtDatas1.Rows[i]["ReqQty"].ToString();
                                    c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 7] = DtDatas1.Rows[i]["Issueqty"].ToString();

                                    c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 8] = DtDatas1.Rows[i]["Excepted"].ToString();

                                    c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 9] = DtDatas1.Rows[i]["ProducedQty"].ToString();
                                    c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 10] = DtDatas1.Rows[i]["Accepted Qty"].ToString();
                                    c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 11] = DtDatas1.Rows[i]["Rejected Qty"].ToString();
                                    c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 12] = DtDatas1.Rows[i]["wip"].ToString();
                                    c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 13] = DtDatas1.Rows[i]["material"].ToString();


                                }
                           


                                if (DtDatas1.Rows.Count > 0)
                                {
                                    for (int j = 0; j < DtDatas1.Rows.Count; j++)
                                    {
                                        //if (DtDatas1.Rows[i]["JobCardNo"].ToString() == DtDatas1.Rows[j]["JobCardNo"].ToString())
                                        //{

                                        if (SW.SWFlexGridCheckReapted(c1FlexGrid1, DtDatas1.Rows[j]["PartCode"].ToString(), 3))
                                        {

                                            //{
                                            c1FlexGrid1.Rows.Count = c1FlexGrid1.Rows.Count + 1;
                                            // FlexMatReqVsIssue.set_IsSubtotal(FlexMatReqVsIssue.Rows - 1, false);
                                            c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 3] = DtDatas1.Rows[j]["PartCode"].ToString();
                                            c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 4] = DtDatas1.Rows[j]["PartName"].ToString();
                                            c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 5] = DtDatas1.Rows[j]["CustomerPartNo"].ToString();

                                            c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 6] = DtDatas1.Rows[j]["ReqQty"].ToString();
                                            c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 7] = DtDatas1.Rows[j]["Issueqty"].ToString();
                                            c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 8] = DtDatas1.Rows[j]["Excepted"].ToString();
                                            c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 9] = DtDatas1.Rows[j]["ProducedQty"].ToString();
                                            c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 10] = DtDatas1.Rows[j]["Accepted Qty"].ToString();
                                            c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 11] = DtDatas1.Rows[j]["Rejected Qty"].ToString();
                                            c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 12] = DtDatas1.Rows[j]["wip"].ToString();
                                            c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 13] = DtDatas1.Rows[j]["material"].ToString();
                                            //c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 12] = DtDatas1.Rows[i - 1]["Produced1"].ToString();
                                            // }
                                        }
                                        // }
                                    }



                                    //if (Convert.ToDouble(c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 6]) > 0)
                                    //{
                                    //    c1FlexGrid1.Rows[c1FlexGrid1.Rows.Count - 1].StyleNew.BackColor = Color.Tomato;
                                    //}

                                }
                              
                            }
                        }
                    }
                }
                SW.SWRowHeaderNocomp(c1FlexGrid1);
                 c1FlexGrid1.AutoSizeCols();
            }


        }


        private void LoadWIP()
        {


            if (CmbType.Text == "Part Wise")
            {
                c1FlexGrid1.Cols.Count = 12;
                c1FlexGrid1.Rows.Count = 1;
                c1FlexGrid1[0, 1] = "JobCard No";
                c1FlexGrid1[0, 2] = "JobCard Date";
                c1FlexGrid1[0, 3] = "Part Code";
                c1FlexGrid1[0, 4] = "Part Name";
                c1FlexGrid1[0, 5] = "Customer Part No";
                //c1FlexGrid1[0, 6] = "MaterialRequest Qty";
                //c1FlexGrid1[0, 7] = "MaterialIssue Qty";
                c1FlexGrid1[0, 6] = "Excepted";
                c1FlexGrid1[0, 7] = "Produced Qty";
                c1FlexGrid1[0, 8] = "Accepted Qty";
                c1FlexGrid1[0, 9] = "Rejected Qty";
                c1FlexGrid1[0, 10] = "WIP";
                c1FlexGrid1[0, 11] = "Material Production Pending";
                DataTable DtDatas2 = new DataTable();

                DtDatas2 = BL.MaterialConsuptionSelect(TxtLocCode.Text, TxtJobcardNo.Text, TxtPartNo.Text, txtfrom.Text, txtto.Text, MdlAuto.StrAccYearNew, "SelectProcessPartWise");



                if (DtDatas2.Rows.Count > 0)
                {

                    c1FlexGrid1.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    //c1FlexGrid1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, c1FlexGrid1.Rows.Count - 1,, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);

                    if (CmbType.Text == "Part Wise")
                    {
                        for (int i = 0; i < DtDatas2.Rows.Count; i++)
                        //{
                        //if (Convert.ToDouble(DtDatas1.Rows[i - 1]["Produced Qty"]) > 0)
                        {
                            if (SW.SWFlexGridCheckReapted(c1FlexGrid1, DtDatas2.Rows[i]["JobCardNo"].ToString(), 1))
                            {
                                c1FlexGrid1.Rows.Add();
                                c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 1] = DtDatas2.Rows[i]["JobCardNo"].ToString();
                                // c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 2] = DtDatas1.Rows[i - 1]["JobCard Date"].ToString();
                                c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 2] = Convert.ToDateTime(SW.SWGet_Name("JobCardDate", "Tbl_JobCard", "JobCardNo", DtDatas2.Rows[i]["JobCardNo"].ToString())).ToString("dd/MM/yyyy");
                                c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 3] = DtDatas2.Rows[i]["PartCode"].ToString();
                                c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 4] = DtDatas2.Rows[i]["PartName"].ToString();
                                c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 5] = DtDatas2.Rows[i]["CustomerPartNo"].ToString();

                                c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 6] = DtDatas2.Rows[i]["Excepted"].ToString();

                                c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 7] = DtDatas2.Rows[i]["ProducedQty"].ToString();
                                c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 8] = DtDatas2.Rows[i]["Accepted Qty"].ToString();
                                c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 9] = DtDatas2.Rows[i]["Rejected Qty"].ToString();
                                c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 10] = DtDatas2.Rows[i]["wip"].ToString();
                                c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 11] = DtDatas2.Rows[i]["material"].ToString();


                            }


                            //if (DtDatas2.Rows.Count > 0)
                            //{
                            //    for (int j = 0; j < DtDatas2.Rows.Count; j++)
                            //    {
                            //        //if (DtDatas1.Rows[i]["JobCardNo"].ToString() == DtDatas1.Rows[j]["JobCardNo"].ToString())
                            //        //{

                            //        if (SW.SWFlexGridCheckReapted(c1FlexGrid1, DtDatas2.Rows[j]["PartCode"].ToString(), 3))
                            //        {

                            //            //{
                            //            c1FlexGrid1.Rows.Count = c1FlexGrid1.Rows.Count + 1;
                            //            // FlexMatReqVsIssue.set_IsSubtotal(FlexMatReqVsIssue.Rows - 1, false);
                            //            c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 3] = DtDatas2.Rows[j]["PartCode"].ToString();
                            //            c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 4] = DtDatas2.Rows[j]["PartName"].ToString();
                            //            c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 5] = DtDatas2.Rows[j]["CustomerPartNo"].ToString();

                            //            //c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 6] = DtDatas2.Rows[j]["ReqQty"].ToString();
                            //            //c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 7] = DtDatas2.Rows[j]["Issueqty"].ToString();
                            //            c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 8] = DtDatas2.Rows[j]["Excepted"].ToString();
                            //            c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 9] = DtDatas2.Rows[j]["ProducedQty"].ToString();
                            //            c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 10] = DtDatas2.Rows[j]["Accepted Qty"].ToString();
                            //            c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 11] = DtDatas2.Rows[j]["Rejected Qty"].ToString();
                            //            c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 12] = DtDatas2.Rows[j]["wip"].ToString();
                            //            c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 13] = DtDatas2.Rows[j]["material"].ToString();
                            //            //c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 12] = DtDatas1.Rows[i - 1]["Produced1"].ToString();
                            //            // }
                            //        }
                            //        // }
                            //    }



                            //    //if (Convert.ToDouble(c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 6]) > 0)
                            //    //{
                            //    //    c1FlexGrid1.Rows[c1FlexGrid1.Rows.Count - 1].StyleNew.BackColor = Color.Tomato;
                            //    //}
                            //}
                        }
                    }
                }
            }
            SW.SWRowHeaderNocomp(c1FlexGrid1);
            c1FlexGrid1.AutoSizeCols();
        }

                //else
                //{
                //    MessageBox.Show("Please Choose Report Type ");
                //}
                // }
            

        
        

        

        private void _btnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = c1FlexGrid1.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            c1FlexGrid1.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.FitToPage);
        }

        private void FrmMaterialConsuption_Load(object sender, EventArgs e)
        {
            try
            {
                //GrdGrnSumm.Rows.Count = 1;
              //  TxtAccountYear.Text = SW.AccountYear();
                // CmbExport.Text = "Excel"; 
                txtfrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                txtto.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(txtto.Text).ToString("MM/dd/yyyy")) == false)
                {
                    txtto.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                TxtLocCode.Focus();
                if (TxtLocCode.Text == "")
                {
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void DTP1_Validated(object sender, EventArgs e)
        {
            try
            {
                if (txtfrom.Text != "")
                {
                    if (txtto.Text != "")
                    {
                        if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(txtto.Text), Convert.ToDateTime(txtfrom.Text), "To Date") == false)
                        {
                            txtfrom.Text = "";
                            txtfrom.Focus();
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

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                txtfrom.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void dateTimePicker2_Validated(object sender, EventArgs e)
        {
            try
            {
                if (txtto.Text != "")
                {
                    if (txtfrom.Text != "")
                    {
                        if (SW.EntryDtChk("To Date", Convert.ToDateTime(txtfrom.Text), Convert.ToDateTime(txtto.Text), "From Date") == false)
                        {
                            txtto.Text = "";
                            txtto.Focus();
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

        private void dateTimePicker2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                txtto.Text = Convert.ToDateTime(dateTimePicker2.Text).ToString("dd/MM/yyyy");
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
