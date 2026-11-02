using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using SWOT_MFG;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class FrmPlanVsActualReport : Form
    {

        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();
        DataTable SelectData = new DataTable();

        //private const int WM_NCLBUTTONDBLCLK = 0xA3;
        //const int WM_SYSCOMMAND = 0x0112;
        //const int SC_MOVE = 0xF010;
        //protected override void WndProc(ref Message m)
        //{
        //    if (m.Msg == WM_NCLBUTTONDBLCLK)
        //    {
        //        m.Result = IntPtr.Zero;
        //        return;
        //    }
        //    else if (m.Msg == WM_SYSCOMMAND)
        //    {
        //        int command = m.WParam.ToInt32() & 0xfff0;
        //        if (command == SC_MOVE)
        //            return;
        //    }
        //    base.WndProc(ref m);
        //}
        public FrmPlanVsActualReport()
        {
            InitializeComponent();
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            DTP1.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            if (Convert.ToDateTime(DTP1.Text) < Convert.ToDateTime(("01/04/" + MdlAuto.StrAccYear.Substring(0, 4))) || Convert.ToDateTime(DTP1.Text) > Convert.ToDateTime(("31/03/" + MdlAuto.StrAccYear.Substring(5, 4))))
            {
                DTP1.Text = "";
                //MessageBox.Show("Date Should be with The current Accounting year", SW.strCompanyName);
            }
        }

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            DTP2.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");

            if (Convert.ToDateTime(DTP2.Text) > SW.SWDateNow())
            {
                DTP2.Text = "";
            }
        }

        private void TxtLocCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmPlanVsActualReport");
                FrmV.Show(this);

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
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmPlanVsActualReport");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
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

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmPlanVsActualReport");
                    FrmV.Show(this);
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void Callsearch(String _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Location":
                        SW.SWComSearch("select distinct a.LocationCode,a.LocationName from Tbl_Location a,UserLocation b where a.LocationCode=b.LocationCode and b.UserName='" + MdlAuto.StrUserName + "'", "Location", "a.LocationCode", "a.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Item":
                        if (TxtJobcardNo.Text == "")
                        {
                            SW.SWComSearch("select distinct a.PartNo,a.PartName,b.CustomerPartNo from Tbl_PrdEntJob a,Tbl_prdenthd c,Tbl_itemHd b where a.ProductionNo=c.ProductionNo and a.PartNo=b.Itemcode and c.LocationCode='" + TxtLocCode.Text + "' and ProductionDate Between Convert(DateTime,'" + DTP1.Text + "',103) and Convert(DateTime,'" + DTP2.Text + "',103)", "Item", "a.PartNo", "a.PartName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("select distinct a.PartNo,a.PartName,b.CustomerPartNo from Tbl_PrdEntJob a,Tbl_prdenthd c,Tbl_itemHd b where a.ProductionNo=c.ProductionNo and a.PartNo=b.Itemcode and c.LocationCode='" + TxtLocCode.Text + "' and a.JobCardNo='" + TxtJobcardNo.Text + "' and ProductionDate Between Convert(DateTime,'" + DTP1.Text + "',103) and Convert(DateTime,'" + DTP2.Text + "',103)", "Item", "a.PartNo", "a.PartName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;

                    case "JobCardNo":
                        if (TxtItemCode.Text == "")
                        {
                            SW.SWComSearch("select distinct a.JobCardNo,d.JobCardDate from Tbl_PrdEntJob a,Tbl_prdenthd c,Tbl_itemHd b,Tbl_JobCard d where a.ProductionNo=c.ProductionNo and a.PartNo=b.Itemcode and a.JobCardNo=d.JobCardNo and c.LocationCode='" + TxtLocCode.Text + "' and c.ProductionDate Between Convert(DateTime,'" + DTP1.Text + "',103) and Convert(DateTime,'" + DTP2.Text + "',103)", "JobCardNo", "a.JobCardNo", "d.JobCardDate", this, "where", "JobCard No", "JobCard Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("select distinct a.JobCardNo,d.JobCardDate from Tbl_PrdEntJob a,Tbl_prdenthd c,Tbl_itemHd b,Tbl_JobCard d where a.ProductionNo=c.ProductionNo and a.PartNo=b.Itemcode and a.JobCardNo=d.JobCardNo and c.LocationCode='" + TxtLocCode.Text + "' and a.PartNo='" + TxtItemCode.Text + "' and c.ProductionDate Between Convert(DateTime,'" + DTP1.Text + "',103) and Convert(DateTime,'" + DTP2.Text + "',103)", "JobCardNo", "a.JobCardNo", "d.JobCardDate", this, "where", "JobCard No", "JobCard Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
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
                        TxtLocCode.Text = FrmView.listvar;
                        TxtLocName.Text = FrmView.ListSubVar;
                        break;

                    case "Item":
                        TxtItemCode.Text = FrmView.listvar;
                        TxtItemName.Text = FrmView.ListSubVar;
                        break;

                    case "JobCardNo":
                        TxtJobcardNo.Text = FrmView.listvar;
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

        private void FrmPlanVsActualReport_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Production", "Plan Vs Actual Report");
            DTP1.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            DTP2.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TxtLocCode.Clear();
            TxtLocName.Clear();
            TxtItemCode.Clear();
            TxtItemName.Clear();
            TxtJobcardNo.Clear();
            SW.SWFormColor(this);
            CategoryList();
            Shift();
            ChkCategoryAll.Checked = true;
        }

        private void Shift()
        {
            DataTable DtTmp = new DataTable();
            DataTable DtTmp1 = new DataTable();
            DataTable dt45 = new DataTable();
            dt45 = BL.planvsactualreport(TxtLocCode.Text, DTP1.Text, DTP2.Text, "SHIFT", DtTmp, dt, dt,"","");
            if (dt45.Rows.Count > 0)
            {
                ChklistShift.Items.Clear();

                for (int i = 0; i < dt45.Rows.Count; i++)
                {
                    ChklistShift.Items.Add(dt45.Rows[i]["MachineNo"].ToString());
                }
            }
        }

        private void CategoryList()
        {
            DataTable DtTmp = new DataTable();
            DataTable DtTmp1 = new DataTable();
            DataTable dt45 = new DataTable();
            dt45 = BL.planvsactualreport(TxtLocCode.Text, DTP1.Text, DTP2.Text, "Machine", DtTmp, DtTmp, dt,"","");
            if (dt45.Rows.Count > 0)
            {
                ChkListCategory.Items.Clear();

                for (int i = 0; i < dt45.Rows.Count; i++)
                {
                    ChkListCategory.Items.Add(dt45.Rows[i]["machineCode"].ToString());
                }
            }
        }

        private void ChkShift_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkShift.Checked == true)
            {
                for (int i = 0; i < ChklistShift.Items.Count; i++)
                {
                    ChklistShift.SetItemChecked(i, true);
                }
            }
            else
            {
                for (int i = 0; i < ChklistShift.Items.Count; i++)
                {
                    ChklistShift.SetItemChecked(i, false);
                }
            }
        }

        private void ChkCategoryAll_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkCategoryAll.Checked == true)
            {
                for (int i = 0; i < ChkListCategory.Items.Count; i++)
                {
                    ChkListCategory.SetItemChecked(i, true);
                }
            }
            else
            {
                for (int i = 0; i < ChkListCategory.Items.Count; i++)
                {
                    ChkListCategory.SetItemChecked(i, false);
                }
            }
        }

        private void button3_Click(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Production", "Plan Vs Actual Report");
            GrdSummary.Rows = 1;
            DTP1.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            DTP2.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TxtLocCode.Clear();
            TxtLocName.Clear();
            TxtItemCode.Clear();
            TxtItemName.Clear();
            TxtJobcardNo.Clear();
            SW.SWFormColor(this);
            CategoryList();
            Shift();
            ChkCategoryAll.Checked = true;
        }

        private void button2_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xlsx)|*.xlsx";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdSummary.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void BtnAction_Click(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Location Code Should not be empty");
                    TxtLocCode.Focus();
                    return;
                }
                LoadReport();
                GrdSummary.AllowSorting = AllowSortingEnum.None;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void LoadReport()
        {
            
           
            DataTable dt = new DataTable();
            DataTable dt1 = new DataTable();
            DataTable dt2 = new DataTable();
            DataTable dt3 = new DataTable();
            DataTable dt4 = new DataTable();
            DataTable dt5 = new DataTable();
            DataTable DtDataAcc = new DataTable();
            DataRow DRows = null;
            DataTable DtAllocateAcc = new DataTable();
            DataRow DRows1 = null;
            DataTable DtDataAcc1 = new DataTable();
            DataTable DtAllocateAcc1 = new DataTable();
            DtDataAcc.Columns.Add(new DataColumn("Operation", typeof(String)));
            DtDataAcc1.Columns.Add(new DataColumn("Shift", typeof(String)));

            GrdSummary.AllowMerging = AllowMergingEnum.RestrictRows;

            for (int i = 0; i < ChkListCategory.Items.Count; i++)
            {
                if (ChkListCategory.GetItemChecked(i))
                {
                    string str = (string)ChkListCategory.Items[i];
                    DRows = DtDataAcc.NewRow();
                    DRows["Operation"] = str;
                    DtDataAcc.Rows.Add(DRows);
                    DtAllocateAcc = DtDataAcc;
                }
                else
                {
                    string str = (string)ChkListCategory.Items[i];
                }
            }
            for (int i = 0; i < ChklistShift.Items.Count; i++)
            {
                if (ChklistShift.GetItemChecked(i))
                {
                    string str = (string)ChklistShift.Items[i];
                    DRows1 = DtDataAcc1.NewRow();
                    DRows1["Shift"] = str;
                    DtDataAcc1.Rows.Add(DRows1);
                    DtAllocateAcc1 = DtDataAcc1;
                }
                else
                {
                    string str = (string)ChklistShift.Items[i];
                }
            }

            if (TxtItemCode.Text == "" && TxtJobcardNo.Text == "")
            {
                dt = BL.planvsactualreport(TxtLocCode.Text, DTP1.Text, DTP2.Text, "Opearation", DtDataAcc, DtDataAcc1, DtDataAcc1,TxtItemCode.Text,TxtJobcardNo.Text);
            }
            else if (TxtItemCode.Text != "" && TxtJobcardNo.Text != "")
            {
                dt = BL.planvsactualreport(TxtLocCode.Text, DTP1.Text, DTP2.Text, "OpearationItem", DtDataAcc, DtDataAcc1, DtDataAcc1, TxtItemCode.Text,TxtJobcardNo.Text);
            }
            else if (TxtItemCode.Text != "" && TxtJobcardNo.Text == "")
            {
                dt = BL.planvsactualreport(TxtLocCode.Text, DTP1.Text, DTP2.Text, "OpearationItemNew", DtDataAcc, DtDataAcc1, DtDataAcc1, TxtItemCode.Text, TxtJobcardNo.Text);
            }
            else if (TxtItemCode.Text == "" && TxtJobcardNo.Text != "")
            {
                dt = BL.planvsactualreport(TxtLocCode.Text, DTP1.Text, DTP2.Text, "OpearationJobCard", DtDataAcc, DtDataAcc1, DtDataAcc1, TxtItemCode.Text, TxtJobcardNo.Text);
            }
            dt1 = BL.planvsactualreport(TxtLocCode.Text, DTP1.Text, DTP2.Text, "Date", DtDataAcc, DtDataAcc1, DtDataAcc1,TxtItemCode.Text,TxtJobcardNo.Text);
            //dt2 = BL.planvsactualreport(TxtLocCode.Text, DTP1.Text, DTP2.Text, "Opearation", DtDataAcc, DtDataAcc1, DtDataAcc1);

            //GrdSummary.AllowMerging = AllowMergingEnum.Free;
            GrdSummary.AllowMerging = AllowMergingEnum.RestrictRows;
            
            GrdSummary.Rows = 3;
            GrdSummary.Cols = 13;
            //GrdSummary.FixedCols = 12;
            GrdSummary.WordWrap = true;

            GrdSummary[0, 0] = "Sl No";
            GrdSummary[1, 0] = "Sl No";
            GrdSummary[2, 0] = "Sl No";
            GrdSummary[0, 1] = "Item Code";
            GrdSummary[1, 1] = "Item Code";
            GrdSummary[2, 1] = "Item Code";
            GrdSummary[0, 2] = "Customer Part No";
            GrdSummary[1, 2] = "Customer Part No";
            GrdSummary[2, 2] = "Customer Part No";
            GrdSummary[0, 3] = "Item Name";
            GrdSummary[1, 3] = "Item Name";
            GrdSummary[2, 3] = "Item Name";
            GrdSummary[0, 4] = "Operation";
            GrdSummary[1, 4] = "Operation";
            GrdSummary[2, 4] = "Operation";
            GrdSummary[0, 5] = "Machine Code";
            GrdSummary[1, 5] = "Machine Code";
            GrdSummary[2, 5] = "Machine Code";
            GrdSummary[0, 6] = "Machine Name";
            GrdSummary[1, 6] = "Machine Name";
            GrdSummary[2, 6] = "Machine Name";
            GrdSummary[0, 7] = "Shift";
            GrdSummary[1, 7] = "Shift";
            GrdSummary[2, 7] = "Shift";
            GrdSummary[0, 8] = "Cycle Time";
            GrdSummary[1, 8] = "Cycle Time";
            GrdSummary[2, 8] = "Cycle Time";
            GrdSummary[0, 9] = "JobCard No";
            GrdSummary[1, 9] = "JobCard No";
            GrdSummary[2, 9] = "JobCard No";
            GrdSummary[0, 10] = "JobCard Date";
            GrdSummary[1, 10] = "JobCard Date";
            GrdSummary[2, 10] = "JobCard Date";
            GrdSummary[0, 11] = "Production No";
            GrdSummary[1, 11] = "Production No";
            GrdSummary[2, 11] = "Production No";
            GrdSummary[0, 12] = "Production Date";
            GrdSummary[1, 12] = "Production Date";
            GrdSummary[2, 12] = "Production Date";

            GrdSummary.set_MergeRow(0, true);
            GrdSummary.set_MergeRow(1, true);
            GrdSummary.set_MergeRow(2, true);
           

            if (dt1.Rows.Count > 0)
            {

                for (int i = 0; i < dt1.Rows.Count; i++)
                {
                    GrdSummary.Cols = GrdSummary.Cols + 5;
                    GrdSummary[0, GrdSummary.Cols - 5] = dt1.Rows[i]["OrderMonth"].ToString();
                    GrdSummary[0, GrdSummary.Cols - 4] = dt1.Rows[i]["OrderMonth"].ToString();
                    GrdSummary[0, GrdSummary.Cols - 3] = dt1.Rows[i]["OrderMonth"].ToString();
                    GrdSummary[0, GrdSummary.Cols - 2] = dt1.Rows[i]["OrderMonth"].ToString();
                    GrdSummary[0, GrdSummary.Cols - 1] = dt1.Rows[i]["OrderMonth"].ToString();
                    GrdSummary[1, GrdSummary.Cols - 5] = dt1.Rows[i]["AllDays"].ToString();
                    GrdSummary[1, GrdSummary.Cols - 4] = dt1.Rows[i]["AllDays"].ToString();
                    GrdSummary[1, GrdSummary.Cols - 3] = dt1.Rows[i]["AllDays"].ToString();
                    GrdSummary[1, GrdSummary.Cols - 2] = dt1.Rows[i]["AllDays"].ToString();
                    GrdSummary[1, GrdSummary.Cols - 1] = dt1.Rows[i]["AllDays"].ToString();
                    GrdSummary[2, GrdSummary.Cols - 5] = "Planned";
                    GrdSummary[2, GrdSummary.Cols - 4] = "Actual";
                    GrdSummary[2, GrdSummary.Cols - 3] = "Rejected";
                    GrdSummary[2, GrdSummary.Cols - 2] = "Rework";
                    GrdSummary[2, GrdSummary.Cols - 1] = "PerFormance";
                }
            }

            int colscount = GrdSummary.Cols;
            if (dt1.Rows.Count > 0)
            {
                for (int l = 0; l < dt.Rows.Count; l++)
                {
                    GrdSummary.Rows = GrdSummary.Rows + 1;
                    GrdSummary[GrdSummary.Rows - 1, 0] = l + 1;
                    GrdSummary[GrdSummary.Rows - 1, 1] = dt.Rows[l]["RetItemCode"].ToString();
                    GrdSummary[GrdSummary.Rows - 1, 2] = dt.Rows[l]["CustomerPartNo"].ToString();
                    GrdSummary[GrdSummary.Rows - 1, 3] = dt.Rows[l]["RetItemName"].ToString();
                    GrdSummary[GrdSummary.Rows - 1, 4] = dt.Rows[l]["OperationName"].ToString();
                    GrdSummary[GrdSummary.Rows - 1, 5] = dt.Rows[l]["MachineCode"].ToString();
                    GrdSummary[GrdSummary.Rows - 1, 6] = dt.Rows[l]["MachineName"].ToString();
                    GrdSummary[GrdSummary.Rows - 1, 7] = dt.Rows[l]["Shift"].ToString();
                    GrdSummary[GrdSummary.Rows - 1, 8] = dt.Rows[l]["CycleTime"].ToString();
                    GrdSummary[GrdSummary.Rows - 1, 9] = dt.Rows[l]["JobCardNo"].ToString();
                    GrdSummary[GrdSummary.Rows - 1, 10] = Convert.ToDateTime(dt.Rows[l]["JobCardDate"]).ToString("dd/MM/yyyy");
                    GrdSummary[GrdSummary.Rows - 1, 11] = dt.Rows[l]["ProductionNo"].ToString();
                    GrdSummary[GrdSummary.Rows - 1, 12] = Convert.ToDateTime(dt.Rows[l]["ProductionDate"]).ToString("dd/MM/yyyy");
                    

                    if (dt.Rows.Count > 0)
                    {
                        for (int k = 13; k < colscount; k += 5)
                        {
                            var Results1 = from row in dt.AsEnumerable()
                                           where ((row.Field<string>("ProductionNo") == Convert.ToString(GrdSummary[GrdSummary.Rows - 1, 11]))
                                           && (row.Field<string>("JobCardNo") == Convert.ToString(GrdSummary[GrdSummary.Rows - 1, 9]))
                                           && (row.Field<string>("JobDate") == Convert.ToString(GrdSummary[1, k])))
                                           select row;

                            DataTable Found1 = new DataTable();
                            if (Results1.Any())
                            {
                                Found1 = Results1.CopyToDataTable();
                            }
                            if (Found1.Rows.Count > 0)
                            {
                                GrdSummary[GrdSummary.Rows - 1, k] = Math.Round(Convert.ToDouble(Found1.Rows[0]["ExpectedCycleQty"].ToString()));
                                GrdSummary[GrdSummary.Rows - 1, k + 1] = Math.Round(Convert.ToDouble(Found1.Rows[0]["AcceptQty"].ToString()));
                                GrdSummary[GrdSummary.Rows - 1, k + 2] = Math.Round(Convert.ToDouble(Found1.Rows[0]["RejQty"].ToString()));
                                GrdSummary[GrdSummary.Rows - 1, k + 3] = Math.Round(Convert.ToDouble(Found1.Rows[0]["ReworkQty"].ToString()));
                                GrdSummary[GrdSummary.Rows - 1, k + 4] = (Convert.ToString(Found1.Rows[0]["Performance"].ToString()));

                                GrdSummary.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdSummary.Rows - 1, 0, GrdSummary.Rows - 1, k + 4, Color.White);

                            }
                            else
                            {
                                GrdSummary.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdSummary.Rows - 1, 0, GrdSummary.Rows - 1, k + 4, Color.White);
                            }
                        }
                    }
                }
            }

            GrdSummary.Cols = GrdSummary.Cols + 5;
            GrdSummary[0, GrdSummary.Cols - 5] = "Planned Total";
            GrdSummary[0, GrdSummary.Cols - 4] = "Actual Total";
            GrdSummary[0, GrdSummary.Cols - 3] = "Rejected Total";
            GrdSummary[0, GrdSummary.Cols - 2] = "Rework Total";
            GrdSummary[0, GrdSummary.Cols - 1] = "Total Performance";
            GrdSummary[1, GrdSummary.Cols - 5] = "Planned Total";
            GrdSummary[1, GrdSummary.Cols - 4] = "Actual Total";
            GrdSummary[1, GrdSummary.Cols - 3] = "Rejected Total";
            GrdSummary[1, GrdSummary.Cols - 2] = "Rework Total";
            GrdSummary[1, GrdSummary.Cols - 1] = "Total Performance";
            GrdSummary[2, GrdSummary.Cols - 5] = "Planned Total";
            GrdSummary[2, GrdSummary.Cols - 4] = "Actual Total";
            GrdSummary[2, GrdSummary.Cols - 3] = "Rejected Total";
            GrdSummary[2, GrdSummary.Cols - 2] = "Rework Total";
            GrdSummary[2, GrdSummary.Cols - 1] = "Total Performance";

            for (int j = 3; j <= GrdSummary.Rows - 1; j++)
            {
                Double Planned = 0, Plannedqty = 0;
                Double Actual = 0, Actualqty = 0;
                Double Rejected = 0, Rejectedqty = 0;
                Double Rework = 0, Reworkqty = 0;
                String TotalPerformance = "";
                for (int i = 13; i < GrdSummary.Cols; i++)
                {
                    if (Convert.ToString(GrdSummary[2, i]) == "Planned")
                    {
                        Planned = Convert.ToDouble(GrdSummary[j, i]);
                        Plannedqty += Planned;
                    }
                    if (Convert.ToString(GrdSummary[2, i]) == "Actual")
                    {
                        Actual = Convert.ToDouble(GrdSummary[j, i]);
                        Actualqty += Actual;
                    }
                    if (Convert.ToString(GrdSummary[2, i]) == "Rejected")
                    {
                        Rejected = Convert.ToDouble(GrdSummary[j, i]);
                        Rejectedqty += Rejected;
                    }
                    if (Convert.ToString(GrdSummary[2, i]) == "Rework")
                    {
                        Rework = Convert.ToDouble(GrdSummary[j, i]);
                        Reworkqty += Rework;
                    }
                }
                if (Plannedqty == 0)
                {
                    TotalPerformance = "0%";
                }
                else if (Actualqty == 0)
                {
                    TotalPerformance = "0%";
                }
                else
                {
                    TotalPerformance = Convert.ToString(Math.Round(((Actualqty / Plannedqty) * 100), 0));
                    TotalPerformance = TotalPerformance + "%";
                }
                GrdSummary[j, GrdSummary.Cols - 5] = Plannedqty;
                GrdSummary[j, GrdSummary.Cols - 4] = Actualqty;
                GrdSummary[j, GrdSummary.Cols - 3] = Rejectedqty;
                GrdSummary[j, GrdSummary.Cols - 2] = Reworkqty;
                GrdSummary[j, GrdSummary.Cols - 1] = TotalPerformance;
            }

            //for (int j = 3; j <= GrdSummary.Rows - 1; j++)
            //{
            //    Double Actual = 0, Actualqty = 0;
            //    for (int i = 13; i < GrdSummary.Cols; i++)
            //    {
            //        if (Convert.ToString(GrdSummary[2, i]) == "Actual")
            //        {
            //            Actual = Convert.ToDouble(GrdSummary[j, i]);
            //            Actualqty += Actual;
            //        }
            //    }
            //    GrdSummary[j, GrdSummary.Cols - 3] = Actualqty;
            //}

            //for (int j = 3; j <= GrdSummary.Rows - 1; j++)
            //{
            //    Double Rejected = 0, Rejectedqty = 0;
            //    for (int i = 13; i < GrdSummary.Cols; i++)
            //    {
            //        if (Convert.ToString(GrdSummary[2, i]) == "Rejected")
            //        {
            //            Rejected = Convert.ToDouble(GrdSummary[j, i]);
            //            Rejectedqty += Rejected;
            //        }
            //    }
            //    GrdSummary[j, GrdSummary.Cols - 2] = Rejectedqty;
            //}

            //for (int j = 3; j <= GrdSummary.Rows - 1; j++)
            //{
            //    Double Rework = 0, Reworkqty = 0;
            //    for (int i = 13; i < GrdSummary.Cols; i++)
            //    {
            //        if (Convert.ToString(GrdSummary[2, i]) == "Rework")
            //        {
            //            Rework = Convert.ToDouble(GrdSummary[j, i]);
            //            Reworkqty += Rework;
            //        }
            //    }
            //    GrdSummary[j, GrdSummary.Cols - 1] = Reworkqty;
            //}


            for (int c = 12; c < GrdSummary.Cols; c++)
            {
                GrdSummary.Subtotal(AggregateEnum.Sum, 0, -1, c, "Total");
                GrdSummary.SubtotalPosition = SubtotalPositionEnum.BelowData;

            }

            Double TotalPlanned = 0, TotalPlannedqty = 0;
            Double TotalActual = 0, TotalActualqty = 0;
            String Performance = "";
            for (int d = 13; d < GrdSummary.Cols - 4; d++)
            {
                //for (int m = GrdSummary.Rows; m <= GrdSummary.Rows; m++)
                //{
                    if (Convert.ToString(GrdSummary[2, d]) == "Planned")
                    {
                       TotalPlanned =  Convert.ToDouble(GrdSummary[GrdSummary.Rows - 1, d]) ;
                       TotalPlannedqty += TotalPlanned;
                    }
                    if (Convert.ToString(GrdSummary[2, d]) == "Actual")
                    {
                        TotalActual = Convert.ToDouble(GrdSummary[GrdSummary.Rows - 1, d]);
                        TotalActualqty += TotalActual;
                    }
                    if (Convert.ToString(GrdSummary[2, d]) == "PerFormance")
                    {
                        Performance = Convert.ToString(Math.Round(((TotalActualqty / TotalPlannedqty) * 100), 0));
                        Performance = Performance + "%";
                        GrdSummary[GrdSummary.Rows - 1, d] = Performance;
                        TotalPlanned = 0;TotalPlannedqty = 0;
                        TotalActual = 0; TotalActualqty = 0;
                        Performance = "";
                    }
               // }
            }

            for (int d = GrdSummary.Cols - 5; d < GrdSummary.Cols; d++)
            {
                if (Convert.ToString(GrdSummary[2, d]) == "Planned Total")
                {
                    TotalPlanned = Convert.ToDouble(GrdSummary[GrdSummary.Rows - 1, d]);
                    TotalPlannedqty += TotalPlanned;
                }
                if (Convert.ToString(GrdSummary[2, d]) == "Actual Total")
                {
                    TotalActual = Convert.ToDouble(GrdSummary[GrdSummary.Rows - 1, d]);
                    TotalActualqty += TotalActual;
                }
                if (Convert.ToString(GrdSummary[2, d]) == "Total Performance")
                {
                    Performance = Convert.ToString(Math.Round(((TotalActualqty / TotalPlannedqty) * 100), 0));
                    Performance = Performance + "%";
                    GrdSummary[GrdSummary.Rows - 1, d] = Performance;
                    TotalPlanned = 0; TotalPlannedqty = 0;
                    TotalActual = 0; TotalActualqty = 0;
                    Performance = "";
                }
            }

            GrdSummary.AutoSizeCols();
            //GrdSummary.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.Free;
            GrdSummary.AllowMerging = AllowMergingEnum.RestrictRows;
            GrdSummary.set_MergeRow(0, true);
            GrdSummary.set_MergeRow(1, true);
            GrdSummary.set_MergeRow(2, true);

            //GrdSummary.set_MergeCol(0, true);
            //GrdSummary.set_MergeCol(1, true);
            //GrdSummary.set_MergeCol(2, true);
            //GrdSummary.set_MergeCol(3, true);
            //GrdSummary.set_MergeCol(4, true);
            //GrdSummary.set_MergeCol(5, true);
            //GrdSummary.set_MergeCol(6, true);
            //GrdSummary.set_MergeCol(7, true);
            //GrdSummary.set_MergeCol(8, true);
            //GrdSummary.set_MergeCol(9, true);
            //GrdSummary.set_MergeCol(10, true);
            //GrdSummary.set_MergeCol(11, true);
            //GrdSummary.set_MergeCol(GrdSummary.Cols - 1, true);
            //GrdSummary.set_MergeCol(GrdSummary.Cols - 2, true);
            //GrdSummary.set_MergeCol(GrdSummary.Cols - 3, true);
            //GrdSummary.set_MergeCol(GrdSummary.Cols - 4, true);

        }

        private void TxtItemCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocCode.Text != "")
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmPlanVsActualReport");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("LocationCode Should Not Be Empty");
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (TxtLocCode.Text != "")
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmPlanVsActualReport");
                        FrmV.Show(this);
                    }
                    else
                    {
                        MessageBox.Show("LocationCode Should Not Be Empty");
                    }
                }
                else
                {
                    e.SuppressKeyPress = false;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (TxtLocCode.Text != "")
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmPlanVsActualReport");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    else
                    {
                        MessageBox.Show("LocationCode Should Not Be Empty");
                    }
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobcardNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocCode.Text != "")
                {
                    Callsearch("JobCardNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmPlanVsActualReport");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("LocationCode Should Not Be Empty");
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtJobcardNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (TxtLocCode.Text != "")
                    {
                        Callsearch("JobCardNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmPlanVsActualReport");
                        FrmV.Show(this);
                    }
                    else
                    {
                        MessageBox.Show("LocationCode Should Not Be Empty");
                    }
                }
                else
                {
                    e.SuppressKeyPress = false;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobcardNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (TxtLocCode.Text != "")
                    {
                        Callsearch("JobCardNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmPlanVsActualReport");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    else
                    {
                        MessageBox.Show("LocationCode Should Not Be Empty");
                    }
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
    }
}
