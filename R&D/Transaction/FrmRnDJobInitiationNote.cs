using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Data.SqlClient;
using System.Windows.Forms;
using System.Data.OleDb;

namespace SWOT_MFG
{
    public partial class FrmRnDJobInitiationNote : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        int _intIncNo;
        SqlConnection Con;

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

        public FrmRnDJobInitiationNote()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void FrmRnDJobInitiationNote_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWLabelColor(this);
                SW.SWGridColor(GrdType);
                SW.SWRowHeaderNo(GrdType);
                SW.SWGridColor(GrdSubAssemply);
                SW.SWRowHeaderNo(GrdSubAssemply);
                SW.SetFunctionalrights("R & D", "Job Initiation Note");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtLocationCode.Focus();
                FillGrid();
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                CodeGen();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CodeGen()
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (TxtLocationCode.Text != "")
                    {
                        _intIncNo = SW.SWGetMaxCode("Tbl_RnDJobInitiationHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                        TxtJobInitiationno.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                        TxtJobInitiationDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                        TxtAccyear.Text = Convert.ToString(SW.STGenAccYear().ToString());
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
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DeleteTable(String Type)
        {
            try
            {
                DataTable DtDelete = new DataTable();
                DtDelete = BL.RnDJobInitiationSelect(Type, TxtLocationCode.Text + TxtJobInitiationno.Text + "/" + TxtAccyear.Text);
                ErrorResult = BL.checkErrorinDatatable(DtDelete);
                if (ErrorResult == "No Error" || ErrorResult == "No Records")
                {
                    MessageBox.Show("" + DtDelete.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                else
                {
                    MessageBox.Show("Error Result :" + ErrorResult.ToString());
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void InsertTable(string Type)
        {
            try
            {
                DataTable DtInsert = new DataTable();
                DataTable DtData = new DataTable();
                DataTable DtAllocate = new DataTable();

                string com = TxtLocationCode.Text + TxtJobInitiationno.Text + "/" + TxtAccyear.Text;
                string JobCard = TxtLocationCode.Text + TxtJobCardNo.Text;
                DataRow DRow = null;


                DtData.Columns.Add(new DataColumn("FGCode", typeof(string)));
                DtData.Columns.Add(new DataColumn("JobInitiationNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("SubAssJobCardNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData.Columns.Add(new DataColumn("BOMQty", typeof(string)));
                DtData.Columns.Add(new DataColumn("UOM", typeof(string)));
                DtData.Columns.Add(new DataColumn("StockQty", typeof(string)));
                DtData.Columns.Add(new DataColumn("JobCardQty", typeof(string)));
                DtData.Columns.Add(new DataColumn("SINO", typeof(int)));

                for (int i = 0; i < GrdSubAssemply.RowCount - 1; i++)
                {
                    DRow = DtData.NewRow();


                    DRow["JobInitiationNo"] = Convert.ToString(com);
                    DRow["SubAssJobCardNo"] = Convert.ToString(GrdSubAssemply.Rows[i].Cells[0].Value);
                    DRow["FGCode"] = Convert.ToString(GrdSubAssemply.Rows[i].Cells[1].Value);
                    DRow["ItemCode"] = Convert.ToString(GrdSubAssemply.Rows[i].Cells[2].Value);
                    DRow["BOMQty"] = Convert.ToString(GrdSubAssemply.Rows[i].Cells[4].Value);
                    DRow["UOM"] = Convert.ToString(GrdSubAssemply.Rows[i].Cells[6].Value);
                    DRow["StockQty"] = Convert.ToString(GrdSubAssemply.Rows[i].Cells[5].Value);
                    DRow["SINO"] = Convert.ToInt32(i + 1);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }

                if (StrAction == "Save")
                {
                    CodeGen();
                }

                DtInsert = BL.RnDGetJobInitiation(com.ToString(), TxtJobInitiationDate.Text, TxtJobInitiationno.Text, TxtAccyear.Text, JobCard.ToString(), TxtJobdate.Text,
                TxtItemCode.Text, TxtGroupcode.Text, TxtUom.Text, TxtJobQty.Text,
                SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), Type, TxtLocationCode.Text, DtAllocate);

                ErrorResult = BL.checkErrorinDatatable(DtInsert);
                if (ErrorResult == "No Error" || ErrorResult == "No Records")
                {
                    MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    SW.SetFunctionalrights("R & D", "Job Initiation Note");
                    GrdSubAssemply.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    TxtLocationCode.Focus();
                    FillGrid();
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                }
                else
                {
                    MessageBox.Show("Error Result :" + ErrorResult.ToString());
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void Callsearch(String _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "JobCard":
                        SW.SWComSearch(" Select distinct JobCardNo,JobCardDate,ItemCode,ItemName from ViwRnDJobInitiationPnd where LocationCode = '" + TxtLocationCode.Text + "'", "JobCard", "JobCardNo", "JobCardDate", this, "where", "JobCard No", "JobCard Date", "Desc", "ItemCode", "Item Code", "ItemName", "Item Name", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "JobCardItem":
                        SW.SWComSearch(" Select distinct  from Tbl_JobCard", "JobCard", "JobCardNo", "JobCardDate", this, "where", "JobCard No", "JobCard Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Location":
                        String StrSql = "SELECT distinct A.LocationCode , B.LocationName,B.StateName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '"+MdlAuto.StrUserName+"'";
                        SW.SWComSearch(StrSql, "Location", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "ASC", "B.StateName", "State Name", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "RnDJobInitiation":
                        SW.SWComSearch("Select distinct A.JobInitiationNo,A.JobInitiationDate,A.JobCardNo,A.ItemCode,B.ItemName from Tbl_RnDJobInitiationHd A,Tbl_ItemHd B where A.ItemCode=B.ItemCode", "RnDJobInitiation", "A.JobInitiationNo", "A.JobInitiationDate", this, "where", "JobInitiation No", "JobInitiation Date", "Desc", ",A.JobCardNo", "JobCard No", "A.ItemCode", "Item Code", "B.ItemName", "Item Name", "", "", "", "", "", 0, "");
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
                    case "RnDJobInitiation":
                        TxtSJobInitiation.Text = FrmView.listvar;
                        break;

                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        TxtJobCardNo.Focus();
                        break;

                    case "JobCard":
                        TxtJobCardNo.Text = FrmView.listvar.Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length));
                        TxtJobdate.Text = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                        TxtItemCode.Text = FrmView.ListSubVar1;
                        TxtItemName.Text = FrmView.ListSubVar2;
                        DataTable DTCall = BL.RnDJobInitiationSelect("JobCardCallSearch", TxtLocationCode.Text + TxtJobCardNo.Text);
                        if (DTCall.Rows.Count > 0)
                        {
                            TxtJobQty.Text = DTCall.Rows[0]["JobCardQty"].ToString();
                            TxtUom.Text = DTCall.Rows[0]["Uom"].ToString();
                            TxtGroupcode.Text = DTCall.Rows[0]["GroupCode"].ToString();
                            TxtGroupname.Text = DTCall.Rows[0]["GroupName"].ToString();
                            TxtJobQty.Text = DTCall.Rows[0]["JobCardQty"].ToString();
                        }
                        SubAssemblyFillGrid();
                        break;

                    //case "Item":
                    //    TxtItemCode.Text = FrmView.listvar;
                    //    TxtItemName.Text = FrmView.ListSubVar;
                    //    TxtJobOrderQty.Text = FrmView.ListSubVar1;
                    //    TxtUom.Text = FrmView.ListSubVar2;
                    //    TxtGroupcode.Text = SW.SWGet_Name("MainGroup", "Tbl_ItemHd", "ItemCode", TxtItemCode.Text);
                    //    TxtGroupname.Text = SW.SWGet_Name("MainGroupName", "Tbl_MainGroup", "MainGroupCode", TxtGroupcode.Text);
                    //    TxtBuffQty.Focus();
                    //    SubAssemblyFillGrid();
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

        private void TxtCustcode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Customer");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDJobInitiation");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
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

        private void TxtCustcode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Customer");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDJobInitiation");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSchno_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("JobWo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDJobInitiation");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSchno_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape)
                {
                    int ascii = Convert.ToInt16(e.KeyCode);
                    if (ascii == 8 || ascii == 46)
                    {
                        TxtJobCardNo.Clear();
                        TxtJobInitiationDate.Clear();
                        TxtItemCode.Clear();
                        TxtItemName.Clear();
                        TxtGroupcode.Clear();
                        TxtGroupname.Clear();
                        TxtUom.Clear();
                        TxtJobQty.Clear();
                        return;
                    }
                    else
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("JobWo");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDJobInitiation");
                            FrmV.Show(this);
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
                    }
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDtTable(string JobInitiationNo)
        {
            try
            {
                GrdSubAssemply.Rows.Clear();
                DataTable dt = BL.RnDJobInitiationSelect("SelectDt", JobInitiationNo);
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdSubAssemply.Rows.Add();

                        GrdSubAssemply.Rows[i].Cells[0].Value = dt.Rows[i]["SubAssJobCardNo"].ToString();
                        GrdSubAssemply.Rows[i].Cells[1].Value = dt.Rows[i]["FGCode"].ToString();
                        GrdSubAssemply.Rows[i].Cells[2].Value = dt.Rows[i]["ItemCode"].ToString();
                        GrdSubAssemply.Rows[i].Cells[3].Value = dt.Rows[i]["ItemName"].ToString();
                        GrdSubAssemply.Rows[i].Cells[4].Value = dt.Rows[i]["BOMQty"].ToString();
                        GrdSubAssemply.Rows[i].Cells[6].Value = dt.Rows[i]["UOM"].ToString();
                        GrdSubAssemply.Rows[i].Cells[5].Value = dt.Rows[i]["StockQty"].ToString();
                        GrdSubAssemply.Rows[i].Cells[7].Value = dt.Rows[i]["JobCardQty"].ToString();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayHeaderTable(String JobInitiationNo, String Type)
        {
            try
            {
                DataTable DT = new DataTable();
                DT = BL.RnDJobInitiationSelect("Select", JobInitiationNo);
                if (DT.Rows.Count > 0)
                {
                    for (int i = 0; i < DT.Rows.Count; i++)
                    {
                        TxtJobCardNo.Text = DT.Rows[i]["JobCardNo"].ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length));
                        if (Convert.ToString(DT.Rows[i]["JobInitiationDate"]) == "")
                        {
                            TxtJobInitiationDate.Text = "";
                        }
                        else
                        {
                            TxtJobInitiationDate.Text = Convert.ToDateTime(DT.Rows[i]["JobInitiationDate"]).ToString("dd/MM/yyyy");
                        }
                        if (Convert.ToString(DT.Rows[i]["JobCardDate"]) == "")
                        {
                            TxtJobdate.Text = "";
                        }
                        else
                        {
                            TxtJobdate.Text = Convert.ToDateTime(DT.Rows[i]["JobCardDate"]).ToString("dd/MM/yyyy");
                        }
                        TxtItemCode.Text = DT.Rows[i]["ItemCode"].ToString();
                        TxtItemName.Text = DT.Rows[i]["ItemName"].ToString();
                        TxtGroupcode.Text = DT.Rows[i]["GroupCode"].ToString();
                        TxtGroupname.Text = DT.Rows[i]["GroupName"].ToString();
                        TxtUom.Text = DT.Rows[i]["Uom"].ToString();
                        TxtJobQty.Text = DT.Rows[i]["JobCardQty"].ToString();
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


        private void TxtJobdate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        e.Handled = true;
                        SW.SWDate(keyascii, TxtJobdate);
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSchdate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        e.Handled = true;
                        //SW.SWDate(keyascii, TxtSchdate);
                    }
                    else
                    {
                        e.Handled = true;
                    }

                    e.Handled = false;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtWodate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        e.Handled = true;
                        SW.SWDate(keyascii, TxtJobInitiationDate);
                    }
                    else
                    {
                        e.Handled = true;
                    }

                    {
                        e.Handled = false;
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

        private void Dtp1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtJobdate.Text = Convert.ToDateTime(Dtp1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Dtp2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                //TxtSchdate.Text = Convert.ToDateTime(Dtp2.Text).ToString("dd/MM/yyyy");
                //if (TxtSchdate.Text != "")
                //{
                //    if (SW.EntryDtChkGrt("Schedule Date", Convert.ToDateTime(TxtJobdate.Text), Convert.ToDateTime(TxtSchdate.Text), "JobInitiation Date") == false)
                //    {
                //        TxtSchdate.Clear();
                //    }
                //}
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Dtp3_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtJobInitiationDate.Text = Convert.ToDateTime(Dtp3.Text).ToString("dd/MM/yyyy");
                if (TxtJobInitiationDate.Text != "")
                {
                    if (SW.EntryDtChkGrt("WO Date", Convert.ToDateTime(TxtJobdate.Text), Convert.ToDateTime(TxtJobInitiationDate.Text), "JobInitiation Date") == false)
                    {
                        TxtJobInitiationDate.Clear();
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

        private void TxtCustname_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtProname_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTypename_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSchno_Enter(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    LblHlp.Visible = true;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSchno_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHlp.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void TxtJobdate_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(lbls2, lbldate, 0);
                lbldate.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobdate_Leave(object sender, EventArgs e)
        {
            try
            {
                lbldate.Visible = false;
                if (TxtJobdate.Text.Length < 10)
                {
                    SW.IsDate(TxtJobdate.Text);
                    TxtJobdate.Clear();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmRnDJobInitiationNote_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSchno_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    int ascii = Convert.ToInt16(e.KeyChar);
                    if (ascii == 8 || ascii == 46)
                    {

                        TxtJobCardNo.Clear();
                        TxtJobInitiationDate.Clear();
                        TxtItemCode.Clear();
                        TxtItemName.Clear();
                        TxtGroupcode.Clear();
                        TxtGroupname.Clear();
                        TxtUom.Clear();
                        TxtJobQty.Clear();
                        return;
                    }
                    else
                    {
                        Callsearch("JobWo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDJobInitiation");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSchdate_Enter(object sender, EventArgs e)
        {
            try
            {
                //SW.VisibleF1Hlp(label10, lbldate, 0);
                lbldate.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSchdate_Leave(object sender, EventArgs e)
        {
            try
            {
                lbldate.Visible = false;
                //if (TxtSchdate.Text.Length < 10)
                //{
                //    SW.IsDate(TxtSchdate.Text);
                //    TxtSchdate.Clear();
                //}
                //else if (TxtSchdate.Text != "")
                //{
                //    if (SW.EntryDtChkGrt("Schedule Date", Convert.ToDateTime(TxtJobdate.Text), Convert.ToDateTime(TxtSchdate.Text), "JobInitiation Date") == false)
                //    {
                //        TxtSchdate.Clear();
                //    }
                //}
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtWodate_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(lbls4, lbldate, 0);
                lbldate.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtWodate_Leave(object sender, EventArgs e)
        {
            try
            {
                lbldate.Visible = false;
                if (TxtJobInitiationDate.Text.Length < 10)
                {
                    SW.IsDate(TxtJobInitiationDate.Text);
                    TxtJobInitiationDate.Clear();
                }
                else if (TxtJobInitiationDate.Text != "")
                {
                    if (SW.EntryDtChkGrt("WO Date", Convert.ToDateTime(TxtJobdate.Text), Convert.ToDateTime(TxtJobInitiationDate.Text), "JobInitiation Date") == false)
                    {
                        TxtJobInitiationDate.Clear();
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

        private void TxtJobno_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtJobInitiationno.Text != "")
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        if (SW.ChkRepeatData("Tbl_RnDJobInitiationHd", "JobInitiationNo", TxtLocationCode.Text + TxtJobInitiationno.Text + "/" + TxtAccyear.Text) == false)
                        {
                            TxtJobInitiationno.Text = "";
                            TxtJobInitiationno.Focus();
                        }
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


        private void TxtJobOrderQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtJobQty.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtUom_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobQty_Leave(object sender, EventArgs e)
        {
            try
            {
                if (TxtJobQty.Text == "")
                {
                    TxtJobQty.Text = "0";
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAccyear_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAccyear_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustname_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CboType_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CboType_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustOrdNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustOrdNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtProname_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void TxtTypename_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobOrderQty_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTotQty_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTotQty_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtBuffQty_Leave(object sender, EventArgs e)
        {
            try
            {
                if (TxtJobQty.Text == "")
                {
                    TxtJobQty.Text = "0";
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmRnDJobInitiationNote_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("R & D", "Job Initiation Note");
                if (e.CloseReason == CloseReason.TaskManagerClosing)
                {
                    SqlConnection con = SW.SwotConnection();
                    con.Open();
                    SqlCommand cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0 Where UserName='" + MdlAuto.StrUserName + "'", con);
                    SqlDataReader TheReader = cmd.ExecuteReader();
                    TheReader.Close();
                    cmd.Dispose();
                    con.Close();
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

        private void JobSch()
        {
            try
            {
                DataTable DtData = new DataTable();
                DataTable DtAllocate = new DataTable();
                DataRow DRow1;
                DtData.Columns.Add(new DataColumn("PartCode", typeof(string)));
                DtData.Columns.Add(new DataColumn("SchNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("Pono", typeof(string)));
                DtData.Columns.Add(new DataColumn("SchQty", typeof(string)));

                String PartCode, SchNo, Pono, SchQty;
                DataSet DS = new DataSet();
                //String StrSql = "select PartCode,SchNo,Pono,SchQty from ViwSchAmd where SchNo='" + Convert.ToString(TxtSchno.Text) + "' AND CustCode='" + TxtCustcode.Text + "' and PartCode='" + FrmView.ListSubVar3 + "' and SchQty>0";
                //SDA.Fill(DS, "ViwSchAmd");
                int row = DS.Tables[0].Rows.Count;
                int a = 0;
                while (a < row)
                {
                    if (DS.Tables[0].Rows[a]["PartCode"] == DBNull.Value)
                    {
                        PartCode = "";
                    }
                    else
                    {
                        PartCode = Convert.ToString(DS.Tables[0].Rows[a]["PartCode"].ToString());
                    }
                    if (DS.Tables[0].Rows[a]["SchNo"] == DBNull.Value)
                    {
                        SchNo = "";
                    }
                    else
                    {
                        SchNo = Convert.ToString(DS.Tables[0].Rows[a]["SchNo"].ToString());
                    }
                    if (DS.Tables[0].Rows[a]["Pono"] == DBNull.Value)
                    {
                        Pono = "";
                    }
                    else
                    {
                        Pono = Convert.ToString(DS.Tables[0].Rows[a]["Pono"].ToString());
                    }
                    if (DS.Tables[0].Rows[a]["SchQty"] == DBNull.Value)
                    {
                        SchQty = "";
                    }
                    else
                    {
                        SchQty = Convert.ToString(DS.Tables[0].Rows[a]["SchQty"].ToString());
                    }
                    DRow1 = DtData.NewRow();
                    DRow1["PartCode"] = PartCode;
                    DRow1["SchNo"] = SchNo;
                    DRow1["Pono"] = Pono;
                    DRow1["SchQty"] = SchQty;
                    DtData.Rows.Add(DRow1);
                    DtAllocate = DtData;
                    a++;
                }

                Con = SW.SwotConnection();
                String StrSql1 = "Delete from Tbl_JobBomSch";
                DataSet DS1 = new DataSet();
                SqlDataAdapter SDA1 = new SqlDataAdapter(StrSql1, Con);
                SDA1.Fill(DS1, "Tbl_JobBomSch");

                for (int i = 0; i < DtData.Rows.Count; i++)
                {
                    String GroupCode = SW.SWGet_Name("TypeCode", "ViwMaterial", "PartNo", DtData.Rows[i]["PartCode"].ToString());
                    String MatName = SW.SWGet_Name("PartName", "ViwSchAmd", "PartCode", DtData.Rows[i]["PartCode"].ToString());
                    Con = SW.SwotConnection();
                    String StrSql2 = "INSERT INTO Tbl_JobBomSch(AssCode,GroupCode,PartCode,PartName,SchNo,WONO,PCode,PQty) VALUES ('" + DtData.Rows[i]["PartCode"].ToString() + "','" + GroupCode + "','" + DtData.Rows[i]["PartCode"].ToString() + "','" + MatName + "','" + DtData.Rows[i]["SchNo"].ToString() + "','" + DtData.Rows[i]["Pono"].ToString() + "','" + DtData.Rows[i]["PartCode"].ToString() + "','" + DtData.Rows[i]["SchQty"].ToString() + "' )";
                    DataSet DS2 = new DataSet();
                    SqlDataAdapter SDA2 = new SqlDataAdapter(StrSql2, Con);
                    SDA2.Fill(DS, "Tbl_JobBomSch");

                    Con = SW.SwotConnection();
                    String StrSql3 = "EXEC JobCardBomSch '" + DtData.Rows[i]["PartCode"].ToString() + "','" + DtData.Rows[i]["PartCode"].ToString() + "','" + DtData.Rows[i]["SchNo"].ToString() + "','" + DtData.Rows[i]["Pono"].ToString() + "','" + DtData.Rows[i]["SchQty"].ToString() + "'";
                    DataSet DS3 = new DataSet();
                    SqlDataAdapter SDA3 = new SqlDataAdapter(StrSql3, Con);
                    SDA2.Fill(DS, "JobCardBomSch");
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void JobWo()
        {
            try
            {
                DataTable DtData = new DataTable();
                DataTable DtAllocate = new DataTable();
                DataRow DRow1;
                DtData.Columns.Add(new DataColumn("PartCode", typeof(string)));
                DtData.Columns.Add(new DataColumn("WoNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("Qty", typeof(string)));
                String PartCode, WoNo, Qty;
                Con = SW.SwotConnection();
                String StrSql = "select PartCode,WoNo,Qty from ViwWoamd where CustCode";
                DataSet DS = new DataSet();
                SqlDataAdapter SDA = new SqlDataAdapter(StrSql, Con);
                SDA.Fill(DS, "ViwWoamd");
                int row = DS.Tables[0].Rows.Count;
                int a = 0;
                while (a < row)
                {
                    if (DS.Tables[0].Rows[a]["PartCode"] == DBNull.Value)
                    {
                        PartCode = "";
                    }
                    else
                    {
                        PartCode = Convert.ToString(DS.Tables[0].Rows[a]["PartCode"].ToString());
                    }
                    if (DS.Tables[0].Rows[a]["WoNo"] == DBNull.Value)
                    {
                        WoNo = "";
                    }
                    else
                    {
                        WoNo = Convert.ToString(DS.Tables[0].Rows[a]["WoNo"].ToString());
                    }
                    if (DS.Tables[0].Rows[a]["Qty"] == DBNull.Value)
                    {
                        Qty = "";
                    }
                    else
                    {
                        Qty = Convert.ToString(DS.Tables[0].Rows[a]["Qty"].ToString());
                    }
                    DRow1 = DtData.NewRow();
                    DRow1["PartCode"] = PartCode;
                    DRow1["WoNo"] = WoNo;
                    DRow1["Qty"] = Qty;
                    DtData.Rows.Add(DRow1);
                    DtAllocate = DtData;
                    a++;
                }

                Con = SW.SwotConnection();
                String StrSql1 = "Delete from Tbl_JobBom";
                DataSet DS1 = new DataSet();
                SqlDataAdapter SDA1 = new SqlDataAdapter(StrSql1, Con);
                SDA1.Fill(DS1, "Tbl_JobBom");

                for (int i = 0; i < DtData.Rows.Count; i++)
                {
                    String GroupCode = SW.SWGet_Name("TypeCode", "ViwMaterial", "PartNo", DtData.Rows[i]["PartCode"].ToString());
                    String MatName = SW.SWGet_Name("PartName", "ViwWoamd", "PartCode", DtData.Rows[i]["PartCode"].ToString());
                    Con = SW.SwotConnection();
                    String StrSql2 = "INSERT INTO Tbl_JobBom(AssCode,GroupCode,PartCode,PartName,WONO,PCode,PQty) VALUES ('" + DtData.Rows[i]["PartCode"].ToString() + "','" + GroupCode + "','" + DtData.Rows[i]["PartCode"].ToString() + "','" + MatName + "','" + DtData.Rows[i]["WoNo"].ToString() + "','" + DtData.Rows[i]["PartCode"].ToString() + "','" + DtData.Rows[i]["Qty"].ToString() + "' )";
                    DataSet DS2 = new DataSet();
                    SqlDataAdapter SDA2 = new SqlDataAdapter(StrSql2, Con);
                    SDA1.Fill(DS2, "Tbl_JobBom");

                    Con = SW.SwotConnection();
                    String StrSql3 = "EXEC JobCardBom '" + DtData.Rows[i]["PartCode"].ToString() + "','" + DtData.Rows[i]["PartCode"].ToString() + "','" + DtData.Rows[i]["WoNo"].ToString() + "','" + DtData.Rows[i]["Qty"].ToString() + "'";
                    DataSet DS3 = new DataSet();
                    SqlDataAdapter SDA3 = new SqlDataAdapter(StrSql3, Con);
                    SDA1.Fill(DS3, "Tbl_JobBom");
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSJobInitiation_TextChanged(object sender, EventArgs e)
        {
            try
            {
                GrdType.Rows.Clear();
                DataTable DT = new DataTable();
                DT = BL.RnDJobInitiationSelect("Select", TxtSJobInitiation.Text);
                for (int i = 0; i < DT.Rows.Count; i++)
                {
                    GrdType.Rows.Add();
                    GrdType.Rows[i].Cells[0].Value = DT.Rows[i]["JobInitiationNo"].ToString();
                    GrdType.Rows[i].Cells[1].Value = Convert.ToDateTime(DT.Rows[i]["JobInitiationDate"]).ToString("dd/MM/yyyy");
                    GrdType.Rows[i].Cells[2].Value = DT.Rows[i]["ItemCode"].ToString();
                    GrdType.Rows[i].Cells[3].Value = DT.Rows[i]["ItemName"].ToString();
                    GrdType.Rows[i].Cells[4].Value = DT.Rows[i]["LocationCode"].ToString();
                    GrdType.Rows[i].Cells[5].Value = DT.Rows[i]["LocationName"].ToString();
                    GrdType.Rows[i].Cells[8].Value = DT.Rows[i]["JobCardNo"].ToString();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FillGrid()
        {
            try
            {
                GrdType.Rows.Clear();
                DataTable DT = new DataTable();
                DT = BL.RnDJobInitiationSelect("FillGrid", "");
                for (int i = 0; i < DT.Rows.Count; i++)
                {
                    GrdType.Rows.Add();
                    GrdType.Rows[i].Cells[0].Value = DT.Rows[i]["JobInitiationNo"].ToString();
                    GrdType.Rows[i].Cells[1].Value = Convert.ToDateTime(DT.Rows[i]["JobInitiationDate"]).ToString("dd/MM/yyyy");
                    GrdType.Rows[i].Cells[2].Value = DT.Rows[i]["ItemCode"].ToString();
                    GrdType.Rows[i].Cells[3].Value = DT.Rows[i]["ItemName"].ToString();
                    GrdType.Rows[i].Cells[4].Value = DT.Rows[i]["LocationCode"].ToString();
                    GrdType.Rows[i].Cells[5].Value = DT.Rows[i]["LocationName"].ToString();
                    GrdType.Rows[i].Cells[8].Value = DT.Rows[i]["JobCardNo"].ToString();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmRnDJobInitiationNote_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                // Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAdmin", "Parent", "Jobcard Details", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "1";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                // Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAdmin", "Parent", "Jobcard Details", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp1 == "")
                {
                    MdlAuto.StrDelete = "0";
                }
                else
                {
                    MdlAuto.StrDelete = "1";
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdType_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdType.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdType.CurrentCell.ColumnIndex == 6)
                    {
                        SW.SetFunctionalrights("R & D", "Job Initiation Note");
                        //FrmRnDJobInitiationNote_Activated("", e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        TxtLocationCode.Text = Convert.ToString(GrdType.CurrentRow.Cells[4].Value);
                        TxtLocationName.Text = Convert.ToString(GrdType.CurrentRow.Cells[5].Value);
                        string spJobInitNo = Convert.ToString(GrdType.CurrentRow.Cells[0].Value);
                        string[] spsjobInit;
                        spsjobInit = spJobInitNo.Split("/".ToCharArray());
                        TxtJobInitiationno.Text = spsjobInit[0].ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length));
                        TxtAccyear.Text = spsjobInit[1].ToString();


                        DisplayHeaderTable(Convert.ToString(GrdType.CurrentRow.Cells[0].Value), "Select");
                        DisplayDtTable(Convert.ToString(GrdType.CurrentRow.Cells[0].Value));
                        TbJobInitiation.SelectedTab = Add;
                        TxtJobCardNo.Focus();
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdType.CurrentCell.ColumnIndex == 7)
                    {
                        SW.SetFunctionalrights("R & D", "Job Initiation Note");
                        //FrmRnDJobInitiationNote_Activated("", e);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        if (SW.ChkReverseData("This JobInitiation No", "Tbl_MatReqDt", "JobCardNo", Convert.ToString(GrdType.CurrentRow.Cells[8].Value), "", "", "Material Reqution"))
                        {
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.RnDJobInitiationSelect("Delete", Convert.ToString(GrdType.CurrentRow.Cells[0].Value));
                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                if (StrDeleteErrorResult == "547")
                                {
                                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                }
                                else if (StrDeleteErrorResult == "No Error")
                                {
                                    MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    TxtSJobInitiation.Clear();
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSJobInitiation_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("RnDJobInitiation");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDJobInitiation");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSJobInitiation_Enter(object sender, EventArgs e)
        {
            try
            {
                label25.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSJobInitiation_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("RnDJobInitiation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDJobInitiation");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSJobInitiation_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("RnDJobInitiation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDJobInitiation");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSJobInitiation_Leave(object sender, EventArgs e)
        {
            try
            {
                label25.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSJobInitiation.Clear();
                FillGrid();
                TxtSJobInitiation.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void SubAssemblyFillGrid()
        {
            try
            {
                DataTable DTSubAssembly = new DataTable();
                DataTable DTMainAssembly = new DataTable();
                DataTable DTSubAssembly1 = new DataTable();

                BL.RnDJobInitiationSelectMrp("Delete", "", "", 0, "");
                if (TxtJobQty.Text == "")
                {
                    TxtJobQty.Text = "0.0";
                }


                // DTMainAssembly = BL.RnDJobInitiationSelectMrp("FillMainAssembly", TxtJobInitiationno.Text, TxtItemCode.Text, Convert.ToDouble(TxtJobQty.Text), "");
                // DTSubAssembly1 = BL.RnDJobInitiationSelectMrp("FillSubAssembly", TxtLocationCode.Text + "" + TxtJobCardNo.Text, "", 0, "");

                DTMainAssembly = BL.RnDJobInitiationSelectMrp("FillMainAssembly", TxtLocationCode.Text + "" + TxtJobCardNo.Text, TxtItemCode.Text, Convert.ToDouble(TxtJobQty.Text), "");
                DTSubAssembly1 = BL.RnDJobInitiationSelectMrp("FillSubAssembly", TxtLocationCode.Text + "" + TxtJobCardNo.Text, "", 0, "");


                for (int i = 0; i < DTSubAssembly1.Rows.Count; i++)
                {
                    BL.RnDJobInitiationSelectMrp("SubAssembly", TxtJobInitiationno.Text, DTSubAssembly1.Rows[i]["ItemCode"].ToString(), Convert.ToDouble(DTSubAssembly1.Rows[i]["JobCardQty"]), DTSubAssembly1.Rows[i]["SubAssJobCardNo"].ToString());
                }




                GrdSubAssemply.Rows.Clear();
                for (int i = 0; i < DTMainAssembly.Rows.Count; i++)
                {
                    GrdSubAssemply.Rows.Add();
                    GrdSubAssemply.Rows[i].Cells[0].Value = TxtLocationCode.Text + "" + TxtJobCardNo.Text;
                    GrdSubAssemply.Rows[i].Cells[1].Value = TxtItemCode.Text;
                    GrdSubAssemply.Rows[i].Cells[2].Value = DTMainAssembly.Rows[i]["ItemCode"].ToString();
                    GrdSubAssemply.Rows[i].Cells[3].Value = SW.SWGetTblFld("ItemName", "Tbl_ItemHd", "ItemCode", DTMainAssembly.Rows[i]["ItemCode"].ToString(), "", "", "", "");
                    GrdSubAssemply.Rows[i].Cells[4].Value = DTMainAssembly.Rows[i]["Qty"].ToString();
                    GrdSubAssemply.Rows[i].Cells[5].Value = SW.SWGet_SumQtyTwo("Quantity", "Tbl_ItemStock", "ItemCode", DTMainAssembly.Rows[i]["ItemCode"].ToString(),"LocationCode",TxtLocationCode.Text);
                    GrdSubAssemply.Rows[i].Cells[6].Value = DTMainAssembly.Rows[i]["UOM"].ToString();
                }

                DTSubAssembly = BL.RnDJobInitiationSelectMrp("FillSubAssembly2", "", "", 0, "");

                int RowCount = 0;

                for (int i = 0; i < DTSubAssembly.Rows.Count; i++)
                {

                    RowCount = GrdSubAssemply.Rows.Count;
                    GrdSubAssemply.Rows.Add();
                    GrdSubAssemply.Rows[RowCount - 1].Cells[0].Value = DTSubAssembly.Rows[i]["JobCardNo"].ToString();
                    GrdSubAssemply.Rows[RowCount - 1].Cells[1].Value = DTSubAssembly.Rows[i]["AssCode"].ToString();
                    GrdSubAssemply.Rows[RowCount - 1].Cells[2].Value = DTSubAssembly.Rows[i]["PartCode"].ToString();
                    GrdSubAssemply.Rows[RowCount - 1].Cells[3].Value = SW.SWGetTblFld("ItemName", "Tbl_ItemHd", "ItemCode", DTSubAssembly.Rows[i]["PartCode"].ToString(), "", "", "", "");
                    GrdSubAssemply.Rows[RowCount - 1].Cells[4].Value = DTSubAssembly.Rows[i]["PQty"].ToString();
                    GrdSubAssemply.Rows[RowCount - 1].Cells[5].Value = SW.SWGet_SumQtyTwo("Quantity", "Tbl_ItemStock", "ItemCode", DTSubAssembly.Rows[i]["PartCode"].ToString(),"LocationCode",TxtLocationCode.Text);
                    GrdSubAssemply.Rows[RowCount - 1].Cells[6].Value = SW.SWGetTblFld("Uom", "Tbl_ItemHd", "ItemCode", DTSubAssembly.Rows[i]["PartCode"].ToString(), "", "", "", "");
                }

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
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
                    if (SW.ChkReverseData("This JobInitiation No", "Tbl_MatReqDt", "JobCardNo", Convert.ToString(GrdType.CurrentRow.Cells[8].Value), "", "", "Material Reqution"))
                    {
                        StrAction = "Update";
                    }
                    else
                    {
                        return;
                    }
                }
                if (TxtJobInitiationno.Text == "")
                {
                    MessageBox.Show("JobInitiation No should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtJobInitiationno.Focus();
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("R & D", "Job Initiation Note");
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    GrdSubAssemply.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    TxtLocationCode.Focus();
                    FillGrid();
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdType_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdType);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TbJobInitiation_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbJobInitiation.SelectedTab.Text == "Edit")
                {
                    GrdSubAssemply.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    FillGrid();
                }
                if (StrAction == "Cancel")
                {
                    GrdSubAssemply.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    TxtLocationCode.Focus();
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDJobInitiation");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                SW.VisibleF1Hlp(LblLoc, LblHlp, 0);
            }
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDJobInitiation");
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

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDJobInitiation");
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

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                LblHlp.Visible = false;
                CodeGen();
            }
        }

        private void TxtJobOrderNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    Callsearch("JobCard");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDJobInitiation");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobOrderNo_Enter(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    SW.VisibleF1Hlp(lbls3, LblHlp, 0);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobOrderNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("JobCard");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDJobInitiation");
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

        private void TxtJobOrderNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("JobCard");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDJobInitiation");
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

        private void TxtJobOrderNo_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHlp.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtJobCardNo.Text != "")
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDJobInitiation");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_Enter(object sender, EventArgs e)
        {
            try
            {
                if (TxtJobCardNo.Text != "")
                {
                    SW.VisibleF1Hlp(lbls5, LblHlp, 0);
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
                if (TxtJobCardNo.Text != "")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDJobInitiation");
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

        private void TxtItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtJobCardNo.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDJobInitiation");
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

        private void TxtItemCode_Leave(object sender, EventArgs e)
        {
            LblHlp.Visible = false;
        }

        private void TxtGroupcode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtGroupcode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobOrderNo_TextChanged(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                CodeGen();
            }
            TxtItemCode.Clear();
            TxtItemName.Clear();
            TxtGroupcode.Clear();
            TxtGroupname.Clear();
            TxtUom.Clear();
            TxtJobQty.Text = "0";
            GrdSubAssemply.Rows.Clear();
        }

        private void GrdSubAssemply_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSubAssemply);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_TextChanged(object sender, EventArgs e)
        {
            TxtJobCardNo.Clear();
            TxtJobInitiationDate.Clear();
            TxtJobInitiationno.Clear();
            TxtAccyear.Clear();
            TxtJobdate.Clear();
            TxtItemCode.Clear();
            TxtItemName.Clear();
            TxtGroupcode.Clear();
            TxtGroupname.Clear();
            TxtUom.Clear();
            TxtJobQty.Text = "0";
            GrdSubAssemply.Rows.Clear();
        }

        private void GrdCodeGen()
        {
            try
            {
                if (GrdSubAssemply.RowCount > 0)
                {
                    for (int i = 0; i < GrdSubAssemply.RowCount; i++)
                    {
                        GrdSubAssemply.Rows[i].Cells[0].Value = TxtJobInitiationno.Text + "-" + Convert.ToString(i + 1) + "/" + TxtAccyear.Text;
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

        private void TxtItemCode_TextChanged(object sender, EventArgs e)
        {
            TxtUom.Clear();
            TxtJobQty.Text = "0";
        }


        private void GrdSubAssemply_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWGridLastColRowGen(GrdSubAssemply, 0, 13);
            }
            if ((int)e.KeyCode == keyCode)
            {
                e.SuppressKeyPress = false;
            }
            else if (e.KeyCode == Keys.F2)
            {
                SW.STRowDelete(GrdSubAssemply);
            }
            else if (e.KeyCode == Keys.F3)
            {
                DataGridViewRow DataGrid = new DataGridViewRow();
                GrdSubAssemply.Rows.Insert(GrdSubAssemply.CurrentRow.Index, DataGrid);
            }
            SW.SWRowHeaderNo(GrdSubAssemply);
        }


        private void TxtJobQty_Enter(object sender, EventArgs e)
        {
            TxtJobQty.SelectAll();
        }

        private void TxtJobQty_TextChanged(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (TxtJobCardNo.Text != "" || TxtJobQty.Text != "")
                {
                    String DtChKQty = SW.SWGetTblFld("JobCardQty", "ViwRnDJobInitiationPnd", "JobCardNo", TxtLocationCode.Text + TxtJobCardNo.Text, "", "", "", "");
                    if (Convert.ToDouble(TxtJobQty.Text) <= Convert.ToDouble(DtChKQty))
                    {
                        SubAssemblyFillGrid();
                    }
                    else
                    {
                        MessageBox.Show("JobInitiation Qty Should not greater then JobCard Qty", SW.strCompanyName, MessageBoxButtons.OK);
                        TxtJobQty.Text = DtChKQty;
                        TxtJobQty.Focus();
                    }
                }
            }
        }
    }
}
            
      