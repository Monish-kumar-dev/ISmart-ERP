using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class FrmQualitySummaryRpt : Form
    {
        SWOTCommon SW = new SWOTCommon();
        String StrAction, ErrorResult, TmpInc;
        int IntIncNo;
        Blayer BL = new Blayer();
        DataTable Dt = new DataTable();
        DataTable DtDatas = new DataTable();
        DataRow DRows = null;
        DataTable DtAllocate = new DataTable();
        DataTable DtAllocatetmp = new DataTable();
        public FrmQualitySummaryRpt()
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

        private void BtnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdQualitySummary.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        public void Callsearch(String _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Instrument":
                        if (CmbQualitySummary.Text != "" && CmbQualitySummary.Text != null)
                        {
                            if (CmbQualitySummary.Text == "Instrument")
                            {
                                string str = "select distinct a.InstrumentCode,a.InstrumentName from Tbl_Instrument a left join Tbl_ItemHd b on a.ItemCode=b.ItemCode where 1=1";
                                if (TxtItemCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "b.ItemName=" + "'" + TxtItemCode.Text + "'";
                                }
                               
                                SW.SWComSearch(str, "Instrument", "a.InstrumentCode", "a.InstrumentName", this, "where", "Instrument Code", "Instrument Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        else
                        {
                            MessageBox.Show("Please select  type");
                            return;
                        }
                        break;
                    case "Item":
                        if (CmbQualitySummary.Text != "" && CmbQualitySummary.Text != null)
                        {
                            if (CmbQualitySummary.Text == "Instrument")
                            {
                                string str = "select distinct a.ItemName,b.ItemCode,a.CustomerPartNo from Tbl_ItemHd a,Tbl_Instrument b where a.ItemCode=b.ItemCode ";
                                if (TxtInstCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "b.InstrumentCode=" + "'" + TxtInstCode.Text + "'";
                                }
                                SW.SWComSearch(str, "Item", "b.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            if (CmbQualitySummary.Text == "Jig/Fixture")
                            {
                                string str = "select distinct b.ItemCode,c.ItemName,c.CustomerPartNo from Tbl_JigHd a,Tbl_JigDt b,Tbl_ItemHd c  where a.FixCode=b.FixCode and b.ItemCode=c.ItemCode";
                                if (TxtFixCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "b.FixCode=" + "'" + TxtFixCode.Text + "'";
                                }
                                SW.SWComSearch(str, "Item", "b.ItemCode", "c.ItemName", this, "where", "Item Code", "Item Name", "Asc", "c.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            }

                            if (CmbQualitySummary.Text == "Gauge")
                            {
                                string str = "select distinct a.ItemCode,b.ItemName,b.CustomerPartNo from Tbl_GaugeDt a,Tbl_ItemHd b where a.ItemCode=b.ItemCode ";
                                if (TxtGaugeCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.GaugeCode=" + "'" + TxtGaugeCode.Text + "'";
                                }
                                SW.SWComSearch(str, "Item", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            }

                            if (CmbQualitySummary.Text == "Lock Realease")
                            {
                                string str = "select distinct a.ItemCode,b.ItemName,b.CustomerPartNo from tbl_pending a,Tbl_ItemHd b,Tbl_VendorHd c where a.ItemCode=b.ItemCode and a.Code=c.PartyCode";
                                if (TxtTransNo.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.TransNo=" + "'" + TxtTransNo.Text + "'";
                                }
                                if (TxtPartyCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.Code=" + "'" + TxtPartyCode.Text + "'";
                                }
                                SW.SWComSearch(str, "Item", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            if (CmbQualitySummary.Text == "Item Specification")
                            {
                                string str = "select distinct a.ItemCode,b.ItemName,b.CustomerPartNo from Tbl_ItemSpecification a,Tbl_ItemHd b where a.ItemCode=b.ItemCode ";
                                if (TxtMainGroup.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.MainGroupCode=" + "'" + TxtMainGroup.Text + "'";
                                }
                                SW.SWComSearch(str, "Item", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        else
                        {
                            MessageBox.Show("Please select  type");
                            return;
                        }
                        break;
                    case "Fix":
                        if (CmbQualitySummary.Text != "" && CmbQualitySummary.Text != null)
                        {
                            if (CmbQualitySummary.Text == "Jig/Fixture")
                            {
                                string str = "select distinct b.FixCode,a.FixName from Tbl_JigHd a,Tbl_JigDt b,Tbl_ItemHd c  where a.FixCode=b.FixCode and b.ItemCode=c.ItemCode ";
                                if (TxtItemCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "c.ItemCode=" + "'" + TxtItemCode.Text + "'";
                                }

                                SW.SWComSearch(str, "Fix", "b.FixCode", "a.FixName", this, "where", "Fix Code", "Fix Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        else
                        {
                            MessageBox.Show("Please select  type");
                            return;
                        }
                        break;
                        case "MainGroup":
                        if (CmbQualitySummary.Text != "" && CmbQualitySummary.Text != null)
                        {
                            if (CmbQualitySummary.Text == "Item Specification")
                            {
                               string str = "select distinct a.MainGroupCode,b.MainGroupName from Tbl_ItemSpecification a,Tbl_MainGroup b where a.MainGroupCode=b.MainGroupCode ";
                                if (TxtItemCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                                }

                               SW.SWComSearch(str, "MainGroup", "a.MainGroupCode", "b.MainGroupName", this, "where", "MainGroup Code", "MainGroup Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                            }
                        }
                        else
                        {
                            MessageBox.Show("Please select  type");
                            return;
                        }
                        break;
                    case "Gauge":
                        if (CmbQualitySummary.Text != "" && CmbQualitySummary.Text != null)
                        {
                            if (CmbQualitySummary.Text == "Gauge")
                            {
                                string str = "select distinct a.GaugeCode,a.GaugeName from Tbl_Gauge a , Tbl_GaugeDt b  where  a.GaugeCode=b.GaugeCode ";
                                if (TxtItemCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "b.ItemCode=" + "'" + TxtItemCode.Text + "'";
                                }

                                SW.SWComSearch(str, "Gauge", "a.GaugeCode", "a.GaugeName", this, "where", "Gauge Code", "Gauge Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        else
                        {
                            MessageBox.Show("Please select  type");
                            return;
                        }
                        break;
                    case "ReasonMaster":
                        if (CmbQualitySummary.Text != "" && CmbQualitySummary.Text != null)
                        {
                            if (CmbQualitySummary.Text == "Reason Master")
                            {
                                string str = "select distinct ReasonCode,ReasonName from Tbl_Reason";
                                SW.SWComSearch(str, "ReasonMaster", "ReasonCode", "ReasonName", this, "", "Reason Code", "Reason Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        else
                        {
                            MessageBox.Show("Please select  type");
                            return;
                        }
                        break;
                       
                    case "PartyCode":
                        if (CmbQualitySummary.Text != "" && CmbQualitySummary.Text != null)
                        {
                            if (CmbQualitySummary.Text == "Lock Realease")
                            {
                                string str = "select distinct a.Code,b.PartyName from tbl_pending a,Tbl_VendorHd b where a.Code=b.PartyCode";
                                if (TxtItemCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                                }
                                if (TxtTransNo.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.TransNo=" + "'" + TxtTransNo.Text + "'";
                                }

                                SW.SWComSearch(str, "PartyCode", "a.Code", "b.PartyName", this, "where", "Party Code", "Party Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        else
                        {
                            MessageBox.Show("Please select  type");
                            return;
                        }
                        break;
                    case "TransNo":
                        if (CmbQualitySummary.Text != "" && CmbQualitySummary.Text != null)
                        {
                            if (CmbQualitySummary.Text == "Lock Realease")
                            {
                                string str = "select distinct a.TransNo,a.TransDate from tbl_pending a,Tbl_ItemHd b,Tbl_VendorHd c where a.ItemCode=b.ItemCode and a.Code=c.PartyCode";
                                if (TxtItemCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                                }
                                if (TxtPartyCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.Code=" + "'" + TxtPartyCode.Text + "'";
                                }

                                SW.SWComSearch(str, "TransNo", "a.TransNo", "a.TransDate", this, "where", "Trans No", "Trans Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        else
                        {
                            MessageBox.Show("Please select  type");
                            return;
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
                    case "Item":
                        TxtItemCode.Text = FrmView.listvar;
                        TxtItemName.Text = FrmView.ListSubVar;
                        break;

                    case "Instrument":
                        TxtInstCode.Text = FrmView.listvar;
                        TxtInstName.Text = FrmView.ListSubVar;
                        break;

                    case "Fix":
                        TxtFixCode.Text = FrmView.listvar;
                        TxtFixName.Text = FrmView.ListSubVar;
                        break;

                    case "Gauge":
                        TxtGaugeCode.Text = FrmView.listvar;
                        TxtGaugeName.Text = FrmView.ListSubVar;
                        break;

                    case "ReasonMaster":
                        TxtReasonCode.Text = FrmView.listvar;
                        TxtReasonName.Text = FrmView.ListSubVar;
                        break;

                    case "PartyCode":
                        TxtPartyCode.Text = FrmView.listvar;
                        txtPartyName.Text = FrmView.ListSubVar;
                        break;

                    case "TransNo":
                        TxtTransNo.Text = FrmView.listvar;
                        TxtTransDate.Text = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                        break;


                    case "MainGroup":
                        TxtMainGroup.Text = FrmView.listvar;
                        TxtMainGroupName.Text = FrmView.ListSubVar;
                        break;


                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmQualitySummaryRpt_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                if (e.CloseReason == CloseReason.TaskManagerClosing)
                {

                    Environment.Exit(0);
                }
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            TxtInstCode.Clear();
            TxtInstName.Clear();
            TxtItemCode.Clear();
            TxtItemName.Clear();
            TxtFixCode.Clear();
            TxtFixName.Clear();
            TxtGaugeCode.Clear();
            TxtGaugeName.Clear();
            TxtReasonCode.Clear();
            TxtReasonName.Clear();
            TxtPartyCode.Clear();
            txtPartyName.Clear();
            TxtTransNo.Clear();
            TxtTransDate.Clear();
            TxtMainGroup.Clear();
            TxtMainGroupName.Clear();
            CmbQualitySummary.SelectedIndex = -1;
            GrdQualitySummary.Rows.Count = 1;
        }
        public void LoadReport()
        {
            if (CmbQualitySummary.Text != "" && CmbQualitySummary.Text != null)
            {
                if (CmbQualitySummary.Text == "Instrument")
                {

                    Double dChkRejectFlag;
                    if (ChkReject.Checked == true)
                    {
                        dChkRejectFlag = 1;
                        
                    }
                    else
                    {
                        dChkRejectFlag = 0;
                       
                    }
                    GrdQualitySummary.Rows.Count = 1;
                    GrdQualitySummary.Cols.Count = 15;
                    GrdQualitySummary[0, 1] = "Instrument Code";
                    GrdQualitySummary[0, 2] = "Instrument Name";
                    GrdQualitySummary[0, 3] = "Item Code";
                    GrdQualitySummary[0, 4] = "Customer PartNo";
                    GrdQualitySummary[0, 5] = "Item Name";
                    GrdQualitySummary[0, 6] = "Range";
                    GrdQualitySummary[0, 7] = "Card No";
                    GrdQualitySummary[0, 8] = "Least Count";
                    GrdQualitySummary[0, 9] = "Calibration Frequency";
                    GrdQualitySummary[0, 10] = "Entry Date";
                    GrdQualitySummary[0, 11] = "Calibration Lab";
                    GrdQualitySummary[0, 12] = "Location";
                    GrdQualitySummary[0, 13] = "Calibration Frequency Type";
                    GrdQualitySummary[0, 14] = "Make";
                    CellStyle cs = GrdQualitySummary.Styles.Add("First");
                    cs.Font = new Font(GrdQualitySummary.Font, FontStyle.Bold);
                    GrdQualitySummary.Rows[0].Style = cs;
                    GrdQualitySummary.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    DtDatas = BL.SelectQualitySummaryRpt(TxtInstCode.Text, TxtItemCode.Text,Convert.ToString(dChkRejectFlag), "", "", "", "", "", CmbQualitySummary.Text);
                    if (DtDatas.Rows.Count > 0)
                    {
                        for (int i = 0; i < DtDatas.Rows.Count; i++)
                        {
                            GrdQualitySummary.Rows.Add();
                            GrdQualitySummary[i + 1, 1] = DtDatas.Rows[i]["InstrumentCode"].ToString();
                            GrdQualitySummary[i + 1, 2] = DtDatas.Rows[i]["InstrumentName"].ToString();
                            GrdQualitySummary[i + 1, 3] = DtDatas.Rows[i]["ItemCode"].ToString();
                            GrdQualitySummary[i + 1, 4] = DtDatas.Rows[i]["CustomerPartNo"].ToString();
                            GrdQualitySummary[i + 1, 5] = DtDatas.Rows[i]["ItemName"].ToString();
                            GrdQualitySummary[i + 1, 6] = DtDatas.Rows[i]["Range"].ToString();
                            GrdQualitySummary[i + 1, 7] = DtDatas.Rows[i]["CardNo"].ToString();
                            GrdQualitySummary[i + 1, 8] = DtDatas.Rows[i]["LeastCount"].ToString();
                            GrdQualitySummary[i + 1, 9] = DtDatas.Rows[i]["CaliFrqNo"].ToString();
                            if (Convert.ToString(DtDatas.Rows[i]["EntryDate"]) == "01/01/1900 12:00:00 AM")
                            {
                                GrdQualitySummary[i + 1, 10] = "";
                            }
                            else if (!String.IsNullOrEmpty(DtDatas.Rows[i]["EntryDate"].ToString()))
                            {

                                GrdQualitySummary[i + 1, 10] = Convert.ToDateTime(DtDatas.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                            }
                            GrdQualitySummary[i + 1, 11] = DtDatas.Rows[i]["CalibrationLab"].ToString();
                            GrdQualitySummary[i + 1, 12] = DtDatas.Rows[i]["Location"].ToString();
                            GrdQualitySummary[i + 1, 13] = DtDatas.Rows[i]["CaliFrqType"].ToString();
                            GrdQualitySummary[i + 1, 14] = DtDatas.Rows[i]["Make"].ToString();
                        }
                        SW.SWRowHeaderNocomp(GrdQualitySummary);
                        GrdQualitySummary.AutoSizeCols();
                    }
                }

                if (CmbQualitySummary.Text == "Jig/Fixture")
                {
                    GrdQualitySummary.Rows.Count = 1;
                    GrdQualitySummary.Cols.Count = 13;
                    GrdQualitySummary[0, 1] = "Fix Code";
                    GrdQualitySummary[0, 2] = "Fix Name";
                    GrdQualitySummary[0, 3] = "Item Code";
                    GrdQualitySummary[0, 4] = "Customer PartNo";
                    GrdQualitySummary[0, 5] = "Item Name";
                    GrdQualitySummary[0, 6] = "Rate";
                    GrdQualitySummary[0, 7] = "Type";
                    GrdQualitySummary[0, 8] = "Date Of Purchase";
                    GrdQualitySummary[0, 9] = "Life";
                    GrdQualitySummary[0, 10] = "Life Type";
                    GrdQualitySummary[0, 11] = "Make";
                    GrdQualitySummary[0, 12] = "Entry Date";
                    CellStyle cs = GrdQualitySummary.Styles.Add("First");
                    cs.Font = new Font(GrdQualitySummary.Font, FontStyle.Bold);
                    GrdQualitySummary.Rows[0].Style = cs;
                    GrdQualitySummary.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    DtDatas = BL.SelectQualitySummaryRpt("", TxtItemCode.Text,TxtFixCode.Text,"","","","","",CmbQualitySummary.Text);
                    if (DtDatas.Rows.Count > 0)
                    {
                        for (int i = 0; i < DtDatas.Rows.Count; i++)
                        {
                            GrdQualitySummary.Rows.Add();
                            GrdQualitySummary[i + 1, 1] = DtDatas.Rows[i]["FixCode"].ToString();
                            GrdQualitySummary[i + 1, 2] = DtDatas.Rows[i]["FixName"].ToString();
                            GrdQualitySummary[i + 1, 3] = DtDatas.Rows[i]["ItemCode"].ToString();
                            GrdQualitySummary[i + 1, 4] = DtDatas.Rows[i]["CustomerPartNo"].ToString();
                            GrdQualitySummary[i + 1, 5] = DtDatas.Rows[i]["ItemName"].ToString();
                            GrdQualitySummary[i + 1, 6] = DtDatas.Rows[i]["Rate"].ToString();
                            GrdQualitySummary[i + 1, 7] = DtDatas.Rows[i]["Type"].ToString();
                            GrdQualitySummary[i + 1, 8] = DtDatas.Rows[i]["DatePur"].ToString();
                            GrdQualitySummary[i + 1, 9] = DtDatas.Rows[i]["Life"].ToString();
                            GrdQualitySummary[i + 1, 10] = DtDatas.Rows[i]["LifeType"].ToString();
                            GrdQualitySummary[i + 1, 11] = DtDatas.Rows[i]["Make"].ToString();
                            if (Convert.ToString(DtDatas.Rows[i]["EntryDate"]) == "01/01/1900 12:00:00 AM")
                            {
                                GrdQualitySummary[i + 1, 12] = "";
                            }
                            else if (!String.IsNullOrEmpty(DtDatas.Rows[i]["EntryDate"].ToString()))
                            {

                                GrdQualitySummary[i + 1, 12] = Convert.ToDateTime(DtDatas.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                            }
                        }
                        SW.SWRowHeaderNocomp(GrdQualitySummary);
                        GrdQualitySummary.AutoSizeCols();
                    }

                }
                if (CmbQualitySummary.Text == "Gauge")
                {
                    if (ChkReject.Checked == true)
                    {
                        GrdQualitySummary.Rows.Count = 1;
                        GrdQualitySummary.Cols.Count = 12;
                        GrdQualitySummary[0, 1] = "Gauge Code";
                        GrdQualitySummary[0, 2] = "Gauge Name";
                        GrdQualitySummary[0, 3] = "Item Code";
                        GrdQualitySummary[0, 4] = "Customer PartNo";
                        GrdQualitySummary[0, 5] = "Item Name";
                        GrdQualitySummary[0, 6] = "Specification";
                        GrdQualitySummary[0, 7] = "Card No";
                        GrdQualitySummary[0, 8] = "Calibration Frequency";
                        GrdQualitySummary[0, 9] = "Calibration Frequency Type";
                        GrdQualitySummary[0, 10] = "Entry Date";
                        GrdQualitySummary[0, 11] = "Calibration Lab";
                        CellStyle cs = GrdQualitySummary.Styles.Add("First");
                        cs.Font = new Font(GrdQualitySummary.Font, FontStyle.Bold);
                        GrdQualitySummary.Rows[0].Style = cs;
                        GrdQualitySummary.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                        DtDatas = BL.SelectQualitySummaryRpt("", TxtItemCode.Text, "", TxtGaugeCode.Text, "", "", "", "", "GaugeRej");
                        if (DtDatas.Rows.Count > 0)
                        {
                            for (int i = 0; i < DtDatas.Rows.Count; i++)
                            {
                                GrdQualitySummary.Rows.Add();
                                GrdQualitySummary[i + 1, 1] = DtDatas.Rows[i]["GaugeCode"].ToString();
                                GrdQualitySummary[i + 1, 2] = DtDatas.Rows[i]["GaugeName"].ToString();
                                GrdQualitySummary[i + 1, 3] = DtDatas.Rows[i]["ItemCode"].ToString();
                                GrdQualitySummary[i + 1, 4] = DtDatas.Rows[i]["CustomerPartNo"].ToString();
                                GrdQualitySummary[i + 1, 5] = DtDatas.Rows[i]["ItemName"].ToString();
                                GrdQualitySummary[i + 1, 6] = DtDatas.Rows[i]["Specification"].ToString();
                                GrdQualitySummary[i + 1, 7] = DtDatas.Rows[i]["CardNo"].ToString();
                                GrdQualitySummary[i + 1, 8] = DtDatas.Rows[i]["CaliFrqNo"].ToString();
                                GrdQualitySummary[i + 1, 9] = DtDatas.Rows[i]["CaliFrqType"].ToString();
                                if (Convert.ToString(DtDatas.Rows[i]["EntryDate"]) == "01/01/1900 12:00:00 AM")
                                {
                                    GrdQualitySummary[i + 1, 10] = "";
                                }
                                else if (!String.IsNullOrEmpty(DtDatas.Rows[i]["EntryDate"].ToString()))
                                {

                                    GrdQualitySummary[i + 1, 10] = Convert.ToDateTime(DtDatas.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                                }
                                GrdQualitySummary[i + 1, 11] = DtDatas.Rows[i]["CalibrationLab"].ToString();

                            }
                            SW.SWRowHeaderNocomp(GrdQualitySummary);
                            GrdQualitySummary.AutoSizeCols();
                        }
                    }
                    else
                    {
                        GrdQualitySummary.Rows.Count = 1;
                        GrdQualitySummary.Cols.Count = 12;
                        GrdQualitySummary[0, 1] = "Gauge Code";
                        GrdQualitySummary[0, 2] = "Gauge Name";
                        GrdQualitySummary[0, 3] = "Item Code";
                        GrdQualitySummary[0, 4] = "Customer PartNo";
                        GrdQualitySummary[0, 5] = "Item Name";
                        GrdQualitySummary[0, 6] = "Specification";
                        GrdQualitySummary[0, 7] = "Card No";
                        GrdQualitySummary[0, 8] = "Calibration Frequency";
                        GrdQualitySummary[0, 9] = "Calibration Frequency Type";
                        GrdQualitySummary[0, 10] = "Entry Date";
                        GrdQualitySummary[0, 11] = "Calibration Lab";
                        CellStyle cs = GrdQualitySummary.Styles.Add("First");
                        cs.Font = new Font(GrdQualitySummary.Font, FontStyle.Bold);
                        GrdQualitySummary.Rows[0].Style = cs;
                        GrdQualitySummary.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                        DtDatas = BL.SelectQualitySummaryRpt("", TxtItemCode.Text, "", TxtGaugeCode.Text, "", "", "", "", CmbQualitySummary.Text);
                        if (DtDatas.Rows.Count > 0)
                        {
                            for (int i = 0; i < DtDatas.Rows.Count; i++)
                            {
                                GrdQualitySummary.Rows.Add();
                                GrdQualitySummary[i + 1, 1] = DtDatas.Rows[i]["GaugeCode"].ToString();
                                GrdQualitySummary[i + 1, 2] = DtDatas.Rows[i]["GaugeName"].ToString();
                                GrdQualitySummary[i + 1, 3] = DtDatas.Rows[i]["ItemCode"].ToString();
                                GrdQualitySummary[i + 1, 4] = DtDatas.Rows[i]["CustomerPartNo"].ToString();
                                GrdQualitySummary[i + 1, 5] = DtDatas.Rows[i]["ItemName"].ToString();
                                GrdQualitySummary[i + 1, 6] = DtDatas.Rows[i]["Specification"].ToString();
                                GrdQualitySummary[i + 1, 7] = DtDatas.Rows[i]["CardNo"].ToString();
                                GrdQualitySummary[i + 1, 8] = DtDatas.Rows[i]["CaliFrqNo"].ToString();
                                GrdQualitySummary[i + 1, 9] = DtDatas.Rows[i]["CaliFrqType"].ToString();
                                if (Convert.ToString(DtDatas.Rows[i]["EntryDate"]) == "01/01/1900 12:00:00 AM")
                                {
                                    GrdQualitySummary[i + 1, 10] = "";
                                }
                                else if (!String.IsNullOrEmpty(DtDatas.Rows[i]["EntryDate"].ToString()))
                                {

                                    GrdQualitySummary[i + 1, 10] = Convert.ToDateTime(DtDatas.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                                }
                                GrdQualitySummary[i + 1, 11] = DtDatas.Rows[i]["CalibrationLab"].ToString();

                            }
                            SW.SWRowHeaderNocomp(GrdQualitySummary);
                            GrdQualitySummary.AutoSizeCols();
                        }
                    }
                }
                if (CmbQualitySummary.Text == "Reason Master")
                {
                    GrdQualitySummary.Rows.Count = 1;
                    GrdQualitySummary.Cols.Count = 6;
                    GrdQualitySummary[0, 1] = "Reason Code";
                    GrdQualitySummary[0, 2] = "Reason Name";
                    GrdQualitySummary[0, 3] = "UserId";
                    GrdQualitySummary[0, 4] = "Entry Date";
                    CellStyle cs = GrdQualitySummary.Styles.Add("First");
                    cs.Font = new Font(GrdQualitySummary.Font, FontStyle.Bold);
                    GrdQualitySummary.Rows[0].Style = cs;
                    GrdQualitySummary.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    GrdQualitySummary[0, 5] = "ReasonType";
                    DtDatas = BL.SelectQualitySummaryRpt("", "", "", "", "", "", "", TxtReasonCode.Text, CmbQualitySummary.Text);
                    if (DtDatas.Rows.Count > 0)
                    {
                        for (int i = 0; i < DtDatas.Rows.Count; i++)
                        {
                            GrdQualitySummary.Rows.Add();
                            GrdQualitySummary[i + 1, 1] = DtDatas.Rows[i]["ReasonCode"].ToString();
                            GrdQualitySummary[i + 1, 2] = DtDatas.Rows[i]["ReasonName"].ToString();
                            GrdQualitySummary[i + 1, 3] = DtDatas.Rows[i]["UserId"].ToString();
                            if (Convert.ToString(DtDatas.Rows[i]["EntryDate"]) == "01/01/1900 12:00:00 AM")
                            {
                                GrdQualitySummary[i + 1, 4] = "";
                            }
                            else if (!String.IsNullOrEmpty(DtDatas.Rows[i]["EntryDate"].ToString()))
                            {

                                GrdQualitySummary[i + 1, 4] = Convert.ToDateTime(DtDatas.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                            }
                            GrdQualitySummary[i + 1, 5] = DtDatas.Rows[i]["ReasonType"].ToString();
                        }
                        SW.SWRowHeaderNocomp(GrdQualitySummary);
                        GrdQualitySummary.AutoSizeCols();
                    }
                }

                    if (CmbQualitySummary.Text == "Item Specification")
                    {
                        GrdQualitySummary.Rows.Count = 1;
                        GrdQualitySummary.Cols.Count = 16;
                        GrdQualitySummary[0, 1] = "Item Code";
                        GrdQualitySummary[0, 2] = "Customer PartNo";
                        GrdQualitySummary[0, 3] = "Item Name";
                        GrdQualitySummary[0, 4] = "MainGroup Code"; 
                        GrdQualitySummary[0, 5] = "MainGroup Name";
                        GrdQualitySummary[0, 6] = "SubGroup Code";
                        GrdQualitySummary[0, 7] = "UOM";
                        GrdQualitySummary[0, 8] = "Characterstics";
                        GrdQualitySummary[0, 9] = "Specification";
                        GrdQualitySummary[0, 10] = "Tolerance Min";
                        GrdQualitySummary[0, 11] = "Tolerance Max";
                        GrdQualitySummary[0, 12] = "Criticality";
                        GrdQualitySummary[0, 13] = "Method Check";
                        //GrdQualitySummary[0, 14] = "Specification Type";
                        GrdQualitySummary[0, 14] = "Type";
                        GrdQualitySummary[0, 15] = "EntryDate";
                       
                        CellStyle cs = GrdQualitySummary.Styles.Add("First");
                        cs.Font = new Font(GrdQualitySummary.Font, FontStyle.Bold);
                        GrdQualitySummary.Rows[0].Style = cs;
                        GrdQualitySummary.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                        DtDatas = BL.SelectQualitySummaryRpt("",TxtItemCode.Text, "", "", "", "", TxtMainGroup.Text,"", CmbQualitySummary.Text);
                        if (DtDatas.Rows.Count > 0)
                        {
                            for (int i = 0; i < DtDatas.Rows.Count; i++)
                            {
                                GrdQualitySummary.Rows.Add();
                                GrdQualitySummary[i + 1, 1] = DtDatas.Rows[i]["ItemCode"].ToString();
                                GrdQualitySummary[i + 1, 2] = DtDatas.Rows[i]["CustomerPartNo"].ToString();
                                GrdQualitySummary[i + 1, 3] = DtDatas.Rows[i]["ItemName"].ToString();
                                GrdQualitySummary[i + 1, 4] = DtDatas.Rows[i]["MainGroupCode"].ToString();
                                GrdQualitySummary[i + 1, 5] = DtDatas.Rows[i]["MainGroupName"].ToString();
                                GrdQualitySummary[i + 1, 6] = DtDatas.Rows[i]["SubGroupCode"].ToString();
                                GrdQualitySummary[i + 1, 7] = DtDatas.Rows[i]["UOM"].ToString();
                                GrdQualitySummary[i + 1, 8] = DtDatas.Rows[i]["Characterstics"].ToString();
                                GrdQualitySummary[i + 1, 9] = DtDatas.Rows[i]["Specification"].ToString();
                                GrdQualitySummary[i + 1, 10] = DtDatas.Rows[i]["Tolerancemin"].ToString();
                                GrdQualitySummary[i + 1, 11] = DtDatas.Rows[i]["Tolerancemax"].ToString();
                                GrdQualitySummary[i + 1, 12] = DtDatas.Rows[i]["Criticality"].ToString();
                                GrdQualitySummary[i + 1, 13] = DtDatas.Rows[i]["MethodCheck"].ToString();
                                GrdQualitySummary[i + 1, 14] = DtDatas.Rows[i]["Type"].ToString();
                                GrdQualitySummary[i + 1, 15] = Convert.ToDateTime(DtDatas.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                               
                            }
                            SW.SWRowHeaderNocomp(GrdQualitySummary);
                            GrdQualitySummary.AutoSizeCols();
                        }

                    }
                    if (CmbQualitySummary.Text == "Lock Realease")
                    {
                        GrdQualitySummary.Rows.Count = 1;
                        GrdQualitySummary.Cols.Count = 10;
                        GrdQualitySummary[0, 1] = "Trans No";
                        GrdQualitySummary[0, 2] = "Trans Date";
                        GrdQualitySummary[0, 3] = "Item Code";
                        GrdQualitySummary[0, 4] = "Customer PartNo";
                        GrdQualitySummary[0, 5] = "Item Name";
                        GrdQualitySummary[0, 6] = "Party Code";
                        GrdQualitySummary[0, 7] = "Party Name";
                        GrdQualitySummary[0, 8] = "Entry Date";
                        GrdQualitySummary[0, 9] = "Type";
                        CellStyle cs = GrdQualitySummary.Styles.Add("First");
                        cs.Font = new Font(GrdQualitySummary.Font, FontStyle.Bold);
                        GrdQualitySummary.Rows[0].Style = cs;
                        GrdQualitySummary.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

                        DtDatas = BL.SelectQualitySummaryRpt("",TxtItemCode.Text,"", "",TxtTransNo.Text,TxtPartyCode.Text, "", "", CmbQualitySummary.Text);
                        if (DtDatas.Rows.Count > 0)
                        {
                            for (int i = 0; i < DtDatas.Rows.Count; i++)
                            {
                                GrdQualitySummary.Rows.Add();
                                GrdQualitySummary[i + 1, 1] = DtDatas.Rows[i]["TransNo"].ToString();

                                if (Convert.ToString(DtDatas.Rows[i]["TransDate"]) == "01/01/1900 12:00:00 AM")
                                {
                                    GrdQualitySummary[i + 1, 2] = "";
                                }
                                else if (!String.IsNullOrEmpty(DtDatas.Rows[i]["TransDate"].ToString()))
                                {

                                    GrdQualitySummary[i + 1, 2] = Convert.ToDateTime(DtDatas.Rows[i]["TransDate"]).ToString("dd/MM/yyyy");
                                }

                                GrdQualitySummary[i + 1, 3] = DtDatas.Rows[i]["ItemCode"].ToString();
                                GrdQualitySummary[i + 1, 4] = DtDatas.Rows[i]["CustomerPartNo"].ToString();
                                GrdQualitySummary[i + 1, 5] = DtDatas.Rows[i]["ItemName"].ToString();
                                GrdQualitySummary[i + 1, 6] = DtDatas.Rows[i]["PartyCode"].ToString();
                                GrdQualitySummary[i + 1, 7] = DtDatas.Rows[i]["PartyName"].ToString();
                                if (Convert.ToString(DtDatas.Rows[i]["EntryDate"]) == "01/01/1900 12:00:00 AM")
                                {
                                    GrdQualitySummary[i + 1, 8] = "";
                                }
                                else if (!String.IsNullOrEmpty(DtDatas.Rows[i]["EntryDate"].ToString()))
                                {

                                    GrdQualitySummary[i + 1, 8] = Convert.ToDateTime(DtDatas.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                                }
                                GrdQualitySummary[i + 1, 9] = DtDatas.Rows[i]["Type"].ToString();


                            }
                            SW.SWRowHeaderNocomp(GrdQualitySummary);
                            GrdQualitySummary.AutoSizeCols();
                        }
                    }
                }
            
        }
        

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            if (CmbQualitySummary.Text != "")
            {
                LoadReport();
            }
            else
            {
                MessageBox.Show("Please Select Type", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
            } 
        }

        private void TxtInstCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbQualitySummary.Text != "")
                {
                    Callsearch("Instrument");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QualitySummaryRpt");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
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

        private void TxtInstCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbQualitySummary.Text != "")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Instrument");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QualitySummaryRpt");
                            FrmV.ShowDialog(this);

                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtInstCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbQualitySummary.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Instrument");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QualitySummaryRpt");
                        FrmV.ShowDialog(this);
                        e.Handled = true;

                    }
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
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

        private void TxtInstCode_Enter(object sender, EventArgs e)
        {
            label5.Visible = true;
        }

        private void TxtInstCode_Leave(object sender, EventArgs e)
        {
            label5.Visible = false;
        }

        private void TxtItemCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbQualitySummary.Text != "")
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QualitySummaryRpt");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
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

        private void TxtItemCode_KeyDown(object sender, KeyEventArgs e)
        {

            try
            {
                if (CmbQualitySummary.Text != "")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Item");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QualitySummaryRpt");
                            FrmV.ShowDialog(this);

                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbQualitySummary.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QualitySummaryRpt");
                        FrmV.ShowDialog(this);
                        e.Handled = true;

                    }
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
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

        private void TxtItemCode_Enter(object sender, EventArgs e)
        {
            label3.Visible = true;
        }

        private void TxtItemCode_Leave(object sender, EventArgs e)
        {
            label3.Visible = false;
        }

        private void TxtFixCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbQualitySummary.Text != "")
                {
                    Callsearch("Fix");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QualitySummaryRpt");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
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

        private void TxtFixCode_KeyDown(object sender, KeyEventArgs e)
        {

            try
            {
                if (CmbQualitySummary.Text != "")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Fix");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QualitySummaryRpt");
                            FrmV.ShowDialog(this);

                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtFixCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbQualitySummary.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Fix");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QualitySummaryRpt");
                        FrmV.ShowDialog(this);
                        e.Handled = true;

                    }
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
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

        private void TxtFixCode_Enter(object sender, EventArgs e)
        {
            label6.Visible = true;
        }

        private void TxtFixCode_Leave(object sender, EventArgs e)
        {
            label6.Visible = false;
        }

        private void TxtGaugeCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbQualitySummary.Text != "")
                {
                    Callsearch("Gauge");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QualitySummaryRpt");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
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

        private void TxtGaugeCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbQualitySummary.Text != "")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Gauge");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QualitySummaryRpt");
                            FrmV.ShowDialog(this);

                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtGaugeCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbQualitySummary.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Gauge");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QualitySummaryRpt");
                        FrmV.ShowDialog(this);
                        e.Handled = true;

                    }
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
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

        private void TxtGaugeCode_Enter(object sender, EventArgs e)
        {
            label8.Visible = true;
        }

        private void TxtGaugeCode_Leave(object sender, EventArgs e)
        {
            label8.Visible = false;
        }

        private void TxtReasonCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbQualitySummary.Text != "")
                {
                    Callsearch("ReasonMaster");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QualitySummaryRpt");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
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

        private void TxtReasonCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbQualitySummary.Text != "")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("ReasonMaster");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QualitySummaryRpt");
                            FrmV.ShowDialog(this);

                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtReasonCode_KeyPress(object sender, KeyPressEventArgs e)
        {

            try
            {
                if (CmbQualitySummary.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("ReasonMaster");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QualitySummaryRpt");
                        FrmV.ShowDialog(this);
                        e.Handled = true;

                    }
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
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

        private void TxtReasonCode_Enter(object sender, EventArgs e)
        {
            label10.Visible = true;
        }

        private void TxtReasonCode_Leave(object sender, EventArgs e)
        {
            label10.Visible = false;
        }

        private void TxtTransNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbQualitySummary.Text != "")
                {
                    Callsearch("TransNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QualitySummaryRpt");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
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

        private void TxtTransNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbQualitySummary.Text != "")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("TransNo");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QualitySummaryRpt");
                            FrmV.ShowDialog(this);

                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtTransNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbQualitySummary.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("TransNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QualitySummaryRpt");
                        FrmV.ShowDialog(this);
                        e.Handled = true;

                    }
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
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

        private void TxtPartyCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbQualitySummary.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("PartyCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QualitySummaryRpt");
                        FrmV.ShowDialog(this);
                        e.Handled = true;

                    }
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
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

        private void TxtPartyCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbQualitySummary.Text != "")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("PartyCode");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QualitySummaryRpt");
                            FrmV.ShowDialog(this);

                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtPartyCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbQualitySummary.Text != "")
                {
                    Callsearch("PartyCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QualitySummaryRpt");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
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

        private void TxtMainGroup_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbQualitySummary.Text != "")
                {
                    Callsearch("MainGroup");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QualitySummaryRpt");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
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

        private void TxtMainGroup_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbQualitySummary.Text != "")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("MainGroup");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QualitySummaryRpt");
                            FrmV.ShowDialog(this);

                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtMainGroup_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbQualitySummary.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("MainGroup");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QualitySummaryRpt");
                        FrmV.ShowDialog(this);
                        e.Handled = true;

                    }
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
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

        private void TxtMainGroup_Enter(object sender, EventArgs e)
        {
            label16.Visible = true;
        }

        private void TxtMainGroup_Leave(object sender, EventArgs e)
        {
            label16.Visible = false;
        }

        private void CmbQualitySummary_SelectedIndexChanged(object sender, EventArgs e)
        {
            GrdQualitySummary.Rows.Count = 0;
            GrdQualitySummary.Rows.Count = 1;
            GrdQualitySummary.Rows.Fixed = 1;
            TxtItemCode.Clear();
            TxtItemName.Clear();
            TxtInstCode.Clear();
            TxtInstName.Clear();
            TxtMainGroup.Clear();
            TxtMainGroupName.Clear();
            TxtReasonCode.Clear();
            TxtReasonName.Clear();
            TxtPartyCode.Clear();
            txtPartyName.Clear();
            TxtFixCode.Clear();
            TxtFixName.Clear();
            TxtTransNo.Clear();
            TxtTransDate.Clear();
            TxtGaugeCode.Clear();
            TxtGaugeName.Clear();
            if (CmbQualitySummary.Text == "Instrument")
            {
                TxtInstCode.Visible=true;
                TxtInstName.Visible = true;
                label1.Visible = true;
                TxtItemCode.Visible = true;
                TxtItemName.Visible = true;
                label2.Visible = true;
                TxtFixCode.Visible = false;
                TxtFixName.Visible = false;
                label7.Visible = false;
                TxtPartyCode.Visible = false;
                txtPartyName.Visible = false;
                label15.Visible = false;
                TxtTransNo.Visible = false;
                TxtTransDate.Visible = false;
                label13.Visible = false;
                TxtReasonCode.Visible = false;
                TxtReasonName.Visible = false;
                label11.Visible = false;
                TxtGaugeCode.Visible = false;
                TxtGaugeName.Visible = false;
                label9.Visible = false;
                TxtMainGroup.Visible = false;
                TxtMainGroupName.Visible = false;
                label17.Visible = false;
                lblrejtd.Visible = true;
                ChkReject.Visible = true;
                TxtItemCode.Clear();
                TxtItemName.Clear();
            }
            if (CmbQualitySummary.Text == "Jig/Fixture")
            {
                TxtInstCode.Visible = false;
                TxtInstName.Visible = false;
                label1.Visible = false;
                TxtItemCode.Visible = true;
                TxtItemName.Visible = true;
                label2.Visible = true;
                TxtFixCode.Visible = true;
                TxtFixName.Visible = true;
                label7.Visible = true;
                TxtPartyCode.Visible = false;
                txtPartyName.Visible = false;
                label15.Visible = false;
                TxtTransNo.Visible = false;
                TxtTransDate.Visible = false;
                label13.Visible = false;
                TxtReasonCode.Visible = false;
                TxtReasonName.Visible = false;
                label11.Visible = false;
                TxtGaugeCode.Visible = false;
                TxtGaugeName.Visible = false;
                label9.Visible = false;
                TxtMainGroup.Visible = false;
                TxtMainGroupName.Visible = false;
                label17.Visible = false;
                TxtItemCode.Clear();
                TxtItemName.Clear();
            }
            if (CmbQualitySummary.Text == "Gauge")
            {
                TxtInstCode.Visible = false;
                TxtInstName.Visible = false;
                label1.Visible = false;
                TxtItemCode.Visible = true;
                TxtItemName.Visible = true;
                label2.Visible = true;
                TxtFixCode.Visible = false;
                TxtFixName.Visible = false;
                label7.Visible = false;
                TxtPartyCode.Visible = false;
                txtPartyName.Visible = false;
                label15.Visible = false;
                TxtTransNo.Visible = false;
                TxtTransDate.Visible = false;
                label13.Visible = false;
                TxtReasonCode.Visible = false;
                TxtReasonName.Visible = false;
                label11.Visible = false;
                TxtGaugeCode.Visible = true;
                TxtGaugeName.Visible = true;
                label9.Visible = true;
                TxtMainGroup.Visible = false;
                TxtMainGroupName.Visible = false;
                label17.Visible = false;
                TxtItemCode.Clear();
                TxtItemName.Clear();
            }
            if (CmbQualitySummary.Text == "Reason Master")
            {
                TxtInstCode.Visible = false;
                TxtInstName.Visible = false;
                label1.Visible = false;
                TxtItemCode.Visible = false;
                TxtItemName.Visible = false;
                label2.Visible = false;
                TxtFixCode.Visible = false;
                TxtFixName.Visible = false;
                label7.Visible = false;
                TxtPartyCode.Visible = false;
                txtPartyName.Visible = false;
                label15.Visible = false;
                TxtTransNo.Visible = false;
                TxtTransDate.Visible = false;
                label13.Visible = false;
                TxtReasonCode.Visible = true;
                TxtReasonName.Visible = true;
                label11.Visible = true;
                TxtGaugeCode.Visible = false;
                TxtGaugeName.Visible = false;
                label9.Visible = false;
                TxtMainGroup.Visible = false;
                TxtMainGroupName.Visible = false;
                label17.Visible = false;
                TxtItemCode.Clear();
                TxtItemName.Clear();
            }
            if (CmbQualitySummary.Text == "Item Specification")
            {
                TxtInstCode.Visible = false;
                TxtInstName.Visible = false;
                label1.Visible = false;
                TxtItemCode.Visible = true;
                TxtItemName.Visible = true;
                label2.Visible = true;
                TxtFixCode.Visible = false;
                TxtFixName.Visible = false;
                label7.Visible = false;
                TxtPartyCode.Visible = false;
                txtPartyName.Visible = false;
                label15.Visible = false;
                TxtTransNo.Visible = false;
                TxtTransDate.Visible = false;
                label13.Visible = false;
                TxtReasonCode.Visible = false;
                TxtReasonName.Visible = false;
                label11.Visible = false;
                TxtGaugeCode.Visible = false;
                TxtGaugeName.Visible = false;
                label9.Visible = false;
                TxtMainGroup.Visible = true;
                TxtMainGroupName.Visible = true;
                label17.Visible = true;
                TxtItemCode.Clear();
                TxtItemName.Clear();

            }
            if (CmbQualitySummary.Text == "Lock Realease")
            {
                TxtInstCode.Visible = false;
                TxtInstName.Visible = false;
                label1.Visible = false;
                TxtItemCode.Visible = true;
                TxtItemName.Visible = true;
                label2.Visible = true;
                TxtFixCode.Visible = false;
                TxtFixName.Visible = false;
                label7.Visible = false;
                TxtPartyCode.Visible = true;
                txtPartyName.Visible = true;
                label15.Visible = true;
                TxtTransNo.Visible = true;
                TxtTransDate.Visible = true;
                label13.Visible = true;
                TxtReasonCode.Visible = false;
                TxtReasonName.Visible = false;
                label11.Visible = false;
                TxtGaugeCode.Visible = false;
                TxtGaugeName.Visible = false;
                label9.Visible = false;
                TxtMainGroup.Visible = false;
                TxtMainGroupName.Visible = false;
                label17.Visible = false;
                TxtItemCode.Clear();
                TxtItemName.Clear();
            }
              
        }

        private void GrdQualitySummary_Click(object sender, EventArgs e)
        {
        }
    }
}
