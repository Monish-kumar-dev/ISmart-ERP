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
    public partial class FrmReworkMaterialRequest : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        int _intInc_No;
        String RMPart = "";
        DataTable DT = new DataTable();
        DataTable DtData1 = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        DataRow DRow1;
        SqlConnection con;
        SqlDataAdapter SDA;
        Double RequiredQty = 0.00;
        Double OldQty = 0.00;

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

        public FrmReworkMaterialRequest()
        {
            InitializeComponent();
        }

        private void FrmReworkMaterialRequest_Load(object sender, EventArgs e)
        {
            try
            {
                // CodeGen();
                SW.SWFormColor(this);
                SW.SWLabelColor(this);
                SW.SWGridColor(GrdType);
                SW.SWRowHeaderNo(GrdType);
                SW.SWGridColor(GrdReqItem);
                SW.SWRowHeaderNo(GrdReqItem);
                SW.SWGridColor(GridMatReq);
                SW.SWRowHeaderNo(GridMatReq);
                SW.SetFunctionalrights("Production", "ReworkMaterial Request");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                GridMatReq.Focus();
                bool flag;

                DtData1.Columns.Add("RequestNo", typeof(String));
                DtData1.Columns.Add("JobcardNo", typeof(String));
                DtData1.Columns.Add("FGCode", typeof(String));
                DtData1.Columns.Add("OperationCode", typeof(String));
                DtData1.Columns.Add("MaterialCode", typeof(String));
                DtData1.Columns.Add("ReqQty", typeof(String));
                DtData1.Columns.Add("ReworkQty", typeof(String));


                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                FillGrid();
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
                        txtAccyr.Text = MdlAuto.StrAccYearNew;
                        _intInc_No = SW.SWGetMaxCode("Tbl_ReworkMatReqHd", "IncNo", "LocationCode", "AccYear", txtAccyr.Text, TxtLocationCode.Text);
                        txtReqNo.Text = Convert.ToString(string.Format("{0:D5}", _intInc_No));
                        txtDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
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


        private void CodeGenNew()
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (TxtLocationCode.Text != "")
                    {
                        txtAccyr.Text = MdlAuto.StrAccYearNew;
                        _intInc_No = SW.SWGetMaxCode("Tbl_ReworkMatReqHd", "IncNo", "LocationCode", "AccYear", txtAccyr.Text, TxtLocationCode.Text);
                        txtReqNo.Text = Convert.ToString(string.Format("{0:D5}", _intInc_No));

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
        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        break;
                    case "SLocation":
                        TxtSLocCode.Text = FrmView.listvar;
                        TxtSLocName.Text = FrmView.ListSubVar;
                        break;
                    //case "Employee":
                    //    txtReqBy.Text = FrmView.ListSubVar;
                    //    txtAppvBy.Focus();
                    //    break;
                    //case "Employ":
                    //    txtAppvBy.Text = FrmView.ListSubVar;
                    //    GridMatReq.Focus();
                    //    break;
                    case "Rework":
                        int RowCount = GridMatReq.RowCount;
                        if ((GridMatReq.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReapted(GridMatReq, FrmView.ListSubVar2, 3))
                            {
                                RowCount = GridMatReq.RowCount;
                                GridMatReq.Rows.Add();
                                GridMatReq.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                                GridMatReq.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                                GridMatReq.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar1;
                                GridMatReq.Rows[RowCount - 1].Cells[3].Value = FrmView.ListSubVar2;
                                GridMatReq.Rows[RowCount - 1].Cells[4].Value = FrmView.ListSubVar3;
                                GridMatReq.Rows[RowCount - 1].Cells[5].Value = FrmView.ListSubVar4;
                                GridMatReq.Rows[RowCount - 1].Cells[2].Selected = true;
                                GridMatReq.CurrentCell = GridMatReq.Rows[RowCount - 1].Cells[2];
                                // GrdReqItem.Rows.Clear();
                            }

                            else
                            {
                                MessageBox.Show("This Operation Code already Exist", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReapted(GridMatReq, FrmView.ListSubVar2, 3))
                            {
                                GridMatReq.CurrentRow.Cells[0].Value = FrmView.listvar;
                                GridMatReq.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                                GridMatReq.CurrentRow.Cells[3].Value = FrmView.ListSubVar2;
                                GridMatReq.CurrentRow.Cells[2].Selected = true;
                                GridMatReq.CurrentCell = GridMatReq.CurrentRow.Cells[2];
                            }
                            else
                            {
                                MessageBox.Show("This Operation Code already Exist", SW.strCompanyName);
                            }
                        }
                        break;

                    case "JobCard":
                        TxtSJobInitiation.Text = FrmView.listvar;

                        break;
                    case "RequestNo":
                        TxtSReq.Text = FrmView.listvar;
                        break;
                    case "FGCode":
                        TxtSItemName.Text = FrmView.listvar;
                        break;

                    case "BOMRev":
                        int rcount = GrdReqItem.RowCount;
                        if ((GrdReqItem.CurrentCell.RowIndex + 1) == rcount)
                        {
                            rcount = GrdReqItem.RowCount;
                            String Norms, ReworkQty = ""; Double ReworkQtyD, NormsD, Mul = 0;
                            GrdReqItem.Rows.Add();
                            GrdReqItem.Rows[rcount - 1].Cells[0].Value = FrmView.listvar;
                            GrdReqItem.Rows[rcount - 1].Cells[1].Value = FrmView.ListSubVar;
                            GrdReqItem.Rows[rcount - 1].Cells[2].Value = SW.SWGet_Name("CustomerPartNo", "ViwItemAllDetails", "ItemCode", FrmView.listvar);
                            GrdReqItem.Rows[rcount - 1].Cells[3].Value = SW.SWGet_Name("UOM", "Tbl_ReWorkStock", "PartCode", FrmView.listvar);
                           // GrdReqItem.Rows[rcount - 1].Cells[4].Value = SW.SWGet_Name("Qty", "Tbl_ReWorkStock", "PartCode", FrmView.listvar);
                            GrdReqItem.Rows[rcount - 1].Cells[4].Value = TxtReworkQty.Text;
                            ReworkQty = (TxtReworkQty.Text);
                            GrdReqItem.Rows[rcount - 1].Cells[5].Value = ReworkQty;

                            
                            Norms = SW.SWGet_Name("QtyinNos", "T001_ToolBomDT", "MaterialCode", FrmView.listvar);
                            ReworkQty = (TxtReworkQty.Text);
                            if (!String.IsNullOrEmpty(ReworkQty))
                            {
                                ReworkQtyD = Convert.ToDouble(ReworkQty);
                            }
                            else
                            {
                                ReworkQtyD = 0;
                            }
                            if (!String.IsNullOrEmpty(Norms))
                            {
                                NormsD = Convert.ToDouble(Norms);
                            }
                            else
                            {
                                NormsD = 0;
                            }
                            //Mul = Convert.ToDouble(ReworkQtyD) * Convert.ToDouble(NormsD);
                            //GrdReqItem.Rows[rcount - 1].Cells[2].Value = (Mul);
                            //GrdReqItem.Rows[rcount - 1].Cells[2].Selected = true;
                            //GrdReqItem.CurrentCell = GrdReqItem.Rows[rcount - 1].Cells[2];
                           // GrdReqItem.Rows[rcount - 1].Cells[5].Value = (Mul);
                            GrdReqItem.Rows[rcount - 1].Cells[5].Selected = true;
                            GrdReqItem.CurrentCell = GrdReqItem.Rows[rcount - 1].Cells[5];
                            // GrdReqItem.Rows.Clear();
                        }
                        else
                        {
                            GrdReqItem.CurrentRow.Cells[0].Value = FrmView.listvar;
                            GrdReqItem.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                            GrdReqItem.CurrentRow.Cells[2].Value = "";
                            GrdReqItem.CurrentRow.Cells[2].Selected = true;
                            GrdReqItem.CurrentCell = GridMatReq.CurrentRow.Cells[2];

                            //GrdReqItem.CurrentRow.Cells[0].Value = FrmView.listvar;
                            //GrdReqItem.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                            //GrdReqItem.CurrentRow.Cells[2].Value = FrmView.ListSubVar1;
                            //GrdReqItem.CurrentRow.Cells[3].Value = FrmView.ListSubVar2;
                            //GrdReqItem.CurrentRow.Cells[4].Value = FrmView.ListSubVar3;
                            //GrdReqItem.CurrentRow.Cells[5].Value = "";
                            //GrdReqItem.CurrentRow.Cells[5].Selected = true;
                            //GrdReqItem.CurrentCell = GridMatReq.CurrentRow.Cells[5];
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                GridMatReq.Visible = true;
                lbldate.Visible = false;
                LblDelRow.Visible = false;
                GrdReqItem.Rows.Clear();
                MainVisibleStatus("Enable");

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void Callsearch(string _strOpt)

        {
            try
            {
                switch (_strOpt)
                {
                    case "Location":
                        String StrSql = "SELECT distinct A.LocationCode , B.LocationName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '" + MdlAuto.StrUserName + "'";
                        SW.SWComSearch(StrSql, "Location", "A.LocationCode", "B.LocationName", this, "", "Location Code", "Location Name", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    //    Callsearch("JobCard");
                    case "JobCard":
                        String Strjobcard = "select b.JobcardNo,a.RequestNo  from Tbl_ReworkMatReqHd a, Tbl_ReworkMatReqDt b  where a.RequestNo = b.RequestNo  ";
                        //SW.SWComSearch(Strjobcard, "JobCard", "b.JobcardNo", "RequestDate", this, "", "", "", "Desc", "Jobcard No", "", "RequestDate", "", "JobcardNo", "", "FGCode", "", "", "", "", 0, "");
                        SW.SWComSearch(Strjobcard, "JobCard", "b.JobcardNo", "a.RequestNo", this, "", "JobCard No", "Request No", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        break;
                    // Callsearch("RequestNo");
                    case "RequestNo":
                        String Strreqno = "select a.RequestNo,b.JobcardNo  from Tbl_ReworkMatReqHd a, Tbl_ReworkMatReqDt b  where a.RequestNo = b.RequestNo  ";
                        //SW.SWComSearch(Strjobcard, "JobCard", "b.JobcardNo", "RequestDate", this, "", "", "", "Desc", "Jobcard No", "", "RequestDate", "", "JobcardNo", "", "FGCode", "", "", "", "", 0, "");
                        SW.SWComSearch(Strreqno, "RequestNo", "a.RequestNo", "b.JobcardNo", this, "", "Request No", "JobCard No", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        break;
                    //Callsearch("FGCode");
                    case "FGCode":
                        String Strfgcode = "select  b.FGCode,a.RequestNo   from Tbl_ReworkMatReqHd a, Tbl_ReworkMatReqDt b  where a.RequestNo = b.RequestNo";
                        //SW.SWComSearch(Strjobcard, "JobCard", "b.JobcardNo", "RequestDate", this, "", "", "", "Desc", "Jobcard No", "", "RequestDate", "", "JobcardNo", "", "FGCode", "", "", "", "", 0, "");
                        SW.SWComSearch(Strfgcode, "FGCode", "b.FGCode", "a.RequestNo", this, "", "FG Code", "Request No", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        break;

                    case "SLocation":
                        String StrSql1 = "SELECT distinct A.LocationCode , B.LocationName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '" + MdlAuto.StrUserName + "'";
                        SW.SWComSearch(StrSql1, "SLocation", "A.LocationCode", "B.LocationName", this, "", "Location Code", "Location Name", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Employee":
                        SW.SWComSearch("select EmployeeCode,EmployeeName from Tbl_EmployeeMaster", "Employee", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Employ":
                        SW.SWComSearch("select EmployeeCode,EmployeeName from Tbl_EmployeeMaster", "Employ", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Rework":
                        if (MdlAuto.CompanyName == "Kusakabe India Private Limited")
                        {
                            SW.SWComSearch("select distinct JobCardNo,PartNo as FGCode,PartName as FGName,OperationCode,OperationName,ReworkQty as JobCardQty from ViwReworkDashBoard", "Rework", "JobCardNo", "FGCode", this, "", "", "", "Desc", "FGName", "", "OperationCode", "", "OperationName", "", "JobCardQty", "", "", "", "", 0, "");
                        }
                        else
                        {
                            //SW.SWComSearch("select distinct JobCardNo,PartCode as FGCode,PartName as FGName,OperationCode,OperationName,ReworkQty as JobCardQty from ProductionRework", "Rework", "JobCardNo", "FGCode", this, "", "", "", "Desc", "FGName", "", "OperationCode", "", "OperationName", "", "JobCardQty", "", "", "", "", 0, "");
                            SW.SWComSearch("select distinct JobCardNo,PartCode as FGCode,PartName as FGName,OperationCode,OperationName,ReworkQty as JobCardQty from ProductionRework1 ", "Rework", "JobCardNo", "FGCode", this, "", "", "", "Desc", "FGName", "", "OperationCode", "", "OperationName", "", "JobCardQty", "", "", "", "", 0, "");
                        }
                        break;
                    case "BOMRev":
                        if (MdlAuto.CompanyName == "Kusakabe India Private Limited")
                        {
                            String StrSql2 = "select b.MaterialCode ,b.MaterialName as MaterialName from T001_ToolBomhd a,T001_ToolBomDt b,Tbl_ItemHd c where a.InternalItemCode=b.FgitemCode and b.MaterialCode=c.ItemCode and a.InternalWoNo=b.InternalWoNo and a.InternalWono<>''  and b.itemcode ='" + TxtItemCode.Text + "' ";
                            SW.SWComSearch(StrSql2, "BOMRev", "b.MaterialCode", "b.MaterialName", this, "where", "Material Code", "Material Name", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        //else
                        //{
                        //    String StrSql2 = "select b.MaterialCode ,b.MaterialName as MaterialName,c.customerpartno from Tbl_BOMHd a,Tbl_BOMDt b,Tbl_ItemHd c where a.PartCode=b.PartCode and b.MaterialCode=c.ItemCode and a.PartCode ='" + TxtItemCode.Text + "' ";
                        //    SW.SWComSearch(StrSql2, "BOMRev", "b.MaterialCode", "b.MaterialName", this, "where", "Material Code", "Material Name", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        //}
                        else
                        {
                            //String StrSql2 = "select b.ItemCode,b.ItemName as PartName,b.CustomerPartNo,a.UOM,a.Qty as StockQty from Tbl_ReWorkStock a,ViwItemAllDetails b where a.PartCode=b.ItemCode and a.PartCode ='" + TxtItemCode.Text + "'   ";

                            String StrSql2 = " select a.OperationCode  as PartCode,a.OperationName as PartName,b.CustomerPartNo,c.UOM,c.Qty as StockQty,c.Qty as ReworkRequestQty  from ProductionRework1 a,ViwItemAllDetails b,Tbl_ReWorkStock c where a.OperationCode=b.ItemCode and b.itemcode=c.PartCode and a.OperationCode='" + TxtItemCode.Text + "' and c.Qty > 0    ";

                            SW.SWComSearch(StrSql2, "BOMRev", "a.PartCode", "b.ItemName", this, "where", "Part Code", "Part Name", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ReworkMaterialRequest");
                    FrmV.Show(this);
                    CodeGen();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(label6, LblHp, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ReworkMaterialRequest");
                        FrmV.Show(this);
                        CodeGen();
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ReworkMaterialRequest");
                    FrmV.Show(this);
                    e.Handled = true;
                    CodeGen();
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                CodeGen();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Validated(object sender, EventArgs e)
        {
            try
            {
                CodeGen();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        //private void txtAppvBy_DoubleClick(object sender, EventArgs e)
        //{
        //    try
        //    {
        //        Callsearch("Employ");
        //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ReworkMaterialRequest");
        //        FrmV.Show(this);
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        MessageBox.Show(ex.Message.ToString());
        //    }  
        //}

        //private void txtAppvBy_KeyDown(object sender, KeyEventArgs e)
        //{
        //    try
        //    {
        //        int keyCode = (int)Keys.F1;
        //        if ((int)e.KeyCode == keyCode)
        //        {
        //            Callsearch("Employ");
        //            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ReworkMaterialRequest");
        //            FrmV.Show(this);
        //        }
        //        else
        //        {
        //            e.SuppressKeyPress = false;
        //            e.Handled = true;
        //        }
        //        e.Handled = true;
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        MessageBox.Show(ex.Message.ToString());
        //    }  
        //}

        //private void txtAppvBy_KeyPress(object sender, KeyPressEventArgs e)
        //{
        //    try
        //    {
        //        if ((BtnSubmit.Text == "&Submit" || BtnSubmit.Text == "&Update") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
        //        {
        //            Callsearch("Employ");
        //            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ReworkMaterialRequest");
        //            FrmV.Show(this);
        //            e.Handled = true;
        //        }
        //        e.Handled = true;
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        MessageBox.Show(ex.Message.ToString());
        //    }  
        //}

        //private void txtAppvBy_Enter(object sender, EventArgs e)
        //{
        //    try
        //    {
        //        SW.VisibleF1Hlp(txtAppvBy, label2, 1);
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        MessageBox.Show(ex.Message.ToString());
        //    }  
        //}

        //private void txtAppvBy_Leave(object sender, EventArgs e)
        //{
        //    try
        //    {
        //        label2.Visible = false;
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        MessageBox.Show(ex.Message.ToString());
        //    }  
        //}

        //private void txtReqBy_DoubleClick(object sender, EventArgs e)
        //{
        //    try
        //    {
        //        Callsearch("Employee");
        //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ReworkMaterialRequest");
        //        FrmV.Show(this);
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        MessageBox.Show(ex.Message.ToString());
        //    }  
        //}

        //private void txtReqBy_Enter(object sender, EventArgs e)
        //{
        //    try
        //    {
        //        SW.VisibleF1Hlp(lbls3, label2, 0);
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        MessageBox.Show(ex.Message.ToString());
        //    }  
        //}

        //private void txtReqBy_KeyDown(object sender, KeyEventArgs e)
        //{

        //    try
        //    {
        //        int keyCode = (int)Keys.F1;
        //        if ((int)e.KeyCode == keyCode)
        //        {
        //            Callsearch("Employee");
        //            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ReworkMaterialRequest");
        //            FrmV.Show(this);
        //        }
        //        else
        //        {
        //            e.SuppressKeyPress = false;
        //            e.Handled = true;
        //        }
        //        e.Handled = true;
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        MessageBox.Show(ex.Message.ToString());
        //    }  

        //}

        //private void txtReqBy_KeyPress(object sender, KeyPressEventArgs e)
        //{
        //    try
        //    {
        //        if ((BtnSubmit.Text == "&Submit" || BtnSubmit.Text == "&Update") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
        //        {
        //            Callsearch("Employee");
        //            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ReworkMaterialRequest");
        //            FrmV.Show(this);
        //            e.Handled = true;
        //        }
        //        e.Handled = true;
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        MessageBox.Show(ex.Message.ToString());
        //    }  
        //}

        //private void txtReqBy_Leave(object sender, EventArgs e)
        //{
        //    try
        //    {
        //        label2.Visible = false;
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        MessageBox.Show(ex.Message.ToString());
        //    }  
        //}

        public void validategrid(string s)
        {
            int dtcount;
            dtcount = int.Parse(GridMatReq.Rows.Count.ToString());

            for (int k = 1; k < dtcount; k++)
            {
                if (GridMatReq.Rows[k].Cells[5].Value != null)
                {
                    if (s == GridMatReq.Rows[k].Cells[5].Value)
                    {
                        MessageBox.Show("Duplicate record not allowed");
                        //GrdReqItem.Rows.Clear();
                        //GridMatReq.Rows.Clear();
                    }
                }
            }

        }



        private void MainVisibleStatus(String Status)
        {
            try
            {
                if (Status == "Disable")
                {
                    groupBox1.Visible = false;
                    groupBox3.Visible = false;
                    groupBox2.Visible = false;
                    GB4.Visible = true;
                    Visiblefalse();
                }
                else
                {
                    groupBox3.Visible = true;
                    GB4.Visible = false;
                    groupBox1.Visible = true;
                    groupBox2.Visible = true;

                    Visibletrue();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Visibletrue()
        {
            try
            {
                foreach (Control ReadOblyFl in this.Controls)
                {
                    if (ReadOblyFl is TextBox)
                        ((TextBox)ReadOblyFl).Visible = true;
                    if (ReadOblyFl is Label)
                        ((Label)ReadOblyFl).Visible = true;
                    if (ReadOblyFl is ComboBox)
                        ((ComboBox)ReadOblyFl).Visible = true;
                    if (ReadOblyFl is DateTimePicker)
                        ((DateTimePicker)ReadOblyFl).Visible = true;
                }

                lbldate.Visible = false;
                LblInsRow.Visible = false;
                LblDelRow.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Visiblefalse()
        {
            try
            {
                foreach (Control ReadOblyFl in this.Controls)
                {
                    if (ReadOblyFl is TextBox)
                        ((TextBox)ReadOblyFl).Visible = false;
                    if (ReadOblyFl is Label)
                        ((Label)ReadOblyFl).Visible = false;
                    if (ReadOblyFl is ComboBox)
                        ((ComboBox)ReadOblyFl).Visible = false;
                    if (ReadOblyFl is DateTimePicker)
                        ((DateTimePicker)ReadOblyFl).Visible = false;
                }
                LblDelRow.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }








        private void TxtItemCode_DoubleClick(object sender, EventArgs e)
        {


        }

        private void GrdReqItem_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {

                if (GrdReqItem.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("BOMRev");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ReworkMaterialRequest");
                    FrmV.Show(this);

                }
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void BtnCancel_Click_1(object sender, EventArgs e)
        {
            try
            {
                GridMatReq.Visible = true;
                lbldate.Visible = false;
                LblDelRow.Visible = false;
                // GrdReqItem.Rows.Clear();
                MainVisibleStatus("Enable");

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdReqItem_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                LBLHELP1.Visible = true;
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (GrdReqItem.CurrentCell.ColumnIndex == 0)
                    {

                        Callsearch("BOMRev");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ReworkMaterialRequest");
                        FrmV.Show(this);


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

        private void GrdReqItem_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdReqItem, 0, 13);
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdReqItem.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("BOMRev");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ReworkMaterialRequest");
                        FrmV.Show(this);
                    }
                }
                if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdReqItem);
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdReqItem.Rows.Insert(GrdReqItem.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdReqItem);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString(), MdlAuto.StrComputerName);
            }
            //try
            //{
            //    LBLHELP1.Visible = true;
            //    int keyCode = (int)Keys.F1;
            //    if (e.KeyCode == Keys.Enter)
            //    {
            //        e.SuppressKeyPress = true;
            //        SW.SWGridLastColRowGen(GrdReqItem, 0, 13);
            //    }
            //    if ((int)e.KeyCode == keyCode)
            //    {
            //        if (GrdReqItem.CurrentCell.ColumnIndex == 0)
            //        {
            //            Callsearch("BOMRev");
            //            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ReworkMaterialRequest");
            //            FrmV.Show(this);


            //        }

            //    }
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    MessageBox.Show(ex.Message.ToString());
            //}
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


                if (txtReqNo.Text == "")
                {
                    MessageBox.Show("Requsition No should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    txtReqNo.Focus();
                }
                else
                {
                    //if (SW.SWGridValidate(GridMatReq))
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

        private void InsertTable(string FlagType)
        {
            try
            {
                if (StrAction == "Save")
                {
                    CodeGenNew();
                }
                DataTable DtInsert = new DataTable();
                DataTable DtData = new DataTable();
                DataTable DtAllocate = new DataTable();
                string com = TxtLocationCode.Text + txtReqNo.Text + "/" + txtAccyr.Text;
                DataRow DRow, DRow1 = null;
                DtData.Columns.Add(new DataColumn("RequestNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("JobcardNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("FGCode", typeof(string)));
                DtData.Columns.Add(new DataColumn("FGName", typeof(string)));
                DtData.Columns.Add(new DataColumn("OperationCode", typeof(string)));
                DtData.Columns.Add(new DataColumn("OperationName", typeof(string)));
                DtData.Columns.Add(new DataColumn("ReworkQty", typeof(string)));
                // DtData.Columns.Add(new DataColumn("SINO", typeof(string)));

                for (int i = 0; i < GridMatReq.RowCount - 1; i++)
                {
                    DRow = DtData.NewRow();
                    DRow["RequestNo"] = Convert.ToString(com);
                    DRow["JobcardNo"] = Convert.ToString(GridMatReq.Rows[i].Cells[0].Value);
                    DRow["FGCode"] = Convert.ToString(GridMatReq.Rows[i].Cells[1].Value);
                    DRow["FGName"] = Convert.ToString(GridMatReq.Rows[i].Cells[2].Value);
                    DRow["OperationCode"] = Convert.ToString(GridMatReq.Rows[i].Cells[3].Value);
                    DRow["OperationName"] = Convert.ToString(GridMatReq.Rows[i].Cells[4].Value);
                    DRow["ReworkQty"] = Convert.ToString(GridMatReq.Rows[i].Cells[5].Value);
                    // DRow["SINO"] = Convert.ToInt32(i + 1);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }
                string JobcardNo;
                JobcardNo = Convert.ToString(GridMatReq.CurrentRow.Cells[0].Value);
                //RequestNo ,RequestDate ,IncNo ,AccYear ,LocationCode ,UserId  ,EntryDate
                
                DtInsert = BL.MaterialReworkReqHd(com, txtDt.Text, txtReqNo.Text, SWOT_MFG.MdlAuto.StrUserName, txtAccyr.Text, TxtLocationCode.Text, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), FlagType, "", "", "", "", "", "", JobcardNo, DtAllocate, DtAllocate1);

                ErrorResult = BL.checkErrorinDatatable(DtInsert);
                if (ErrorResult == "No Error" || ErrorResult == "No Records")
                {
                    MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                    DtData1.Rows.Clear();
                    DtData.Rows.Clear();
                    GrdReqItem.Rows.Clear();
                    GridMatReq.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    SW.SetFunctionalrights("Production", "ReworkMaterial Request");
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");

                    GrdReqItem.Focus();
                    FillGrid();
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    }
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

        private void FillGrid()
        {
            try
            {
                GrdType.Rows.Clear();
                DataTable DtFill = new DataTable();
                DtFill = BL.MaterialReworkReqselect("FillGrid", TxtSReq.Text, TxtSLocCode.Text, TxtSJobInitiation.Text, TxtItemCode.Text, TxtFrom.Text, TxtTo.Text, "");
                int row = DtFill.Rows.Count;
                GrdType.Rows.Clear();
                for (int i = 0; i < row; i++)
                {
                    GrdType.Rows.Add();
                    GrdType.Rows[i].Cells[0].Value = DtFill.Rows[i]["RequestNo"].ToString();
                    GrdType.Rows[i].Cells[1].Value = Convert.ToDateTime(DtFill.Rows[i]["RequestDate"]).ToString("dd/MM/yyyy");
                    GrdType.Rows[i].Cells[2].Value = DtFill.Rows[i]["JobCardNo"].ToString();
                    GrdType.Rows[i].Cells[3].Value = DtFill.Rows[i]["FGCode"].ToString();
                    GrdType.Rows[i].Cells[4].Value = DtFill.Rows[i]["LocationCode"].ToString();
                    GrdType.Rows[i].Cells[5].Value = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", "");
                    //string ItemCode = SW.SWGet_Name("ItemCode", "Tbl_JobInitiationHd", "JobInitiationNo", DtFill.Rows[i]["JobInitiationNo"].ToString());
                    //GrdType.Rows[i].Cells[5].Value = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", ItemCode);
                }

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FillInnerGrid(DataTable DataTab, string st)
        {
            try
            {
                if (GridMatReq.CurrentRow.Cells[0].Value.ToString() != string.Empty)
                {
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtData1")
                    {
                        GrdReqItem.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        string ReworkQty = "";
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            //(DtData1.Rows[inti]["JobCardNo"].ToString() == Convert.ToString(GridMatReq.CurrentRow.Cells[0].Value))
                            if ((DtData1.Rows[inti]["RequestNo"].ToString() == TxtLocationCode.Text + txtReqNo.Text + "/" + txtAccyr.Text.Trim()) && (DtData1.Rows[inti]["JobCardNo"].ToString() == Convert.ToString(GridMatReq.CurrentRow.Cells[0].Value)) && (DtData1.Rows[inti]["OperationCode"].ToString() == Convert.ToString(GridMatReq.CurrentRow.Cells[3].Value)))
                            {
                                GrdReqItem.Rows.Add();
                                GrdReqItem.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["MaterialCode"].ToString();
                                GrdReqItem.Rows[intr].Cells[1].Value = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DataTab.Rows[inti]["MaterialCode"].ToString());
                                GrdReqItem.Rows[intr].Cells[2].Value = SW.SWGet_Name("CustomerPartNo", "ViwItemAllDetails", "ItemCode", DataTab.Rows[inti]["MaterialCode"].ToString());
                                GrdReqItem.Rows[intr].Cells[3].Value = SW.SWGet_Name("UOM", "Tbl_ReWorkStock", "PartCode", DataTab.Rows[inti]["MaterialCode"].ToString());

                                //GrdReqItem.Rows[intr].Cells[0].Value = FrmView.listvar;
                                //GrdReqItem.Rows[intr].Cells[1].Value = FrmView.ListSubVar;
                                //GrdReqItem.Rows[intr].Cells[2].Value = SW.SWGet_Name("CustomerPartNo", "ViwItemAllDetails", "ItemCode", FrmView.listvar);
                                //GrdReqItem.Rows[intr].Cells[3].Value = SW.SWGet_Name("UOM", "Tbl_ReWorkStock", "PartCode", FrmView.listvar);
                             //   GrdReqItem.Rows[intr].Cells[4].Value = SW.SWGet_Name("Qty", "Tbl_ReWorkStock", "PartCode", FrmView.listvar);

                                GrdReqItem.Rows[intr].Cells[4].Value  = TxtReworkQty.Text;
                               // GrdReqItem.Rows[intr].Cells[5].Value= Convert.ToString(GridMatReq.CurrentRow.Cells[5].Value);
                                ReworkQty = (TxtReworkQty.Text);
                                GrdReqItem.Rows[intr].Cells[5].Value = ReworkQty;
                                intr += 1;
                            }
                        }
                    }


                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FillInnerGridNew(DataTable DataTab, string st)
        {
            try
            {
                if (GridMatReq.CurrentRow.Cells[3].Value.ToString() != string.Empty)
                {
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtData1")
                    {
                        GrdReqItem.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData1.Rows[inti]["RequestNo"].ToString() == TxtLocationCode.Text + txtReqNo.Text + "/" + txtAccyr.Text.Trim()) & (DtData1.Rows[inti]["MaterialCode"].ToString() == Convert.ToString(GridMatReq.CurrentRow.Cells[3].Value)))
                            {

                                GrdReqItem.Rows.Add();
                        
                                GrdReqItem.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["MaterialCode"].ToString();
                                GrdReqItem.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["MaterialName"].ToString();
                                GrdReqItem.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["ReqQty"].ToString();
                                intr += 1;
                                intr += 1;
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void InnerDataDel(DataTable DT1)
        {
            try
            {
                String ReqNo = Convert.ToString(TxtLocationCode.Text + txtReqNo.Text + "/" + txtAccyr.Text);
                int j = 0;
                j = DT1.Rows.Count;

                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        String JobCardNo = Convert.ToString(GridMatReq.CurrentRow.Cells[0].Value);
                        String FGCode = Convert.ToString(GridMatReq.CurrentRow.Cells[1].Value);
                        String OperationCode = Convert.ToString(GridMatReq.CurrentRow.Cells[3].Value);
                        //DRow1["FGCode"] = Convert.ToString(GridMatReq.CurrentRow.Cells[1].Value);
                        // DRow1["OperationCode"] = Convert.ToString(GridMatReq.CurrentRow.Cells[3].Value);
                        // DtData1.Rows[j - 1][0].ToString() == ReqNo &
                        if ((DtData1.Rows[j - 1][1].ToString() == JobCardNo) & DtData1.Rows[j - 1][2].ToString() == FGCode & DtData1.Rows[j - 1][3].ToString() == OperationCode)
                        {
                            DtData1.Rows.Remove(DtData1.Rows[j - 1]);
                        }
                        j -= 1;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void InnerDataDelNew(DataTable DT1)
        {
            try
            {
                String ReqNo = Convert.ToString(TxtLocationCode.Text + txtReqNo.Text + "/" + txtAccyr.Text);
                int j = 0;
                j = DT1.Rows.Count;

                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        //String JobCardNo = Convert.ToString(TxtLocationCode.Text + GridMatReq.CurrentRow.Cells[0].Value);
                        String FgCode = Convert.ToString(GridMatReq.CurrentRow.Cells[1].Value);

                        if (DtData1.Rows[j - 1][0].ToString() == ReqNo & DtData1.Rows[j - 1][2].ToString() == FgCode)
                        {
                            DtData1.Rows.Remove(DtData1.Rows[j - 1]);
                        }
                        j -= 1;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void InnerDataDelF2(DataTable DT1, String JobCardNo, String ItemCode)
        {
            try
            {
                String VntReqNo = Convert.ToString(TxtLocationCode.Text + txtReqNo.Text + "/" + txtAccyr.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData1.Rows[j - 1][0].ToString() == VntReqNo & (DtData1.Rows[j - 1][1].ToString() == JobCardNo)) && (DtData1.Rows[j - 1][0].ToString() == VntReqNo & (DtData1.Rows[j - 1][2].ToString() == ItemCode)))
                        {
                            DtData1.Rows.Remove(DtData1.Rows[j - 1]);
                        }
                        j -= 1;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnOk_Click(object sender, EventArgs e)
        {
            try
            {
                if (SW.SWGridValidate(GrdReqItem))
                {
                    InnerDataDel(DtData1);
                    int count = GrdReqItem.RowCount;
                    for (int i = 0; i < GrdReqItem.RowCount - 1; i++)
                    {
                        String com = TxtLocationCode.Text + txtReqNo.Text + "/" + txtAccyr.Text;
                        DRow1 = DtData1.NewRow();
                        int Count = GridMatReq.CurrentCell.RowIndex + 1;
                        DRow1["RequestNo"] = com;
                        DRow1["JobCardNo"] = Convert.ToString(GridMatReq.CurrentRow.Cells[0].Value);
                        DRow1["FGCode"] = Convert.ToString(GridMatReq.CurrentRow.Cells[1].Value);
                        DRow1["OperationCode"] = Convert.ToString(GridMatReq.CurrentRow.Cells[3].Value);
                        DRow1["MaterialCode"] = Convert.ToString(GrdReqItem.Rows[i].Cells[0].Value);
                        DRow1["ReqQty"] = Convert.ToString(GrdReqItem.Rows[i].Cells[5].Value);
                        DRow1["ReworkQty"] = Convert.ToString(GridMatReq.CurrentRow.Cells[5].Value);
                        DtData1.Rows.Add(DRow1);
                        DtAllocate1 = DtData1;
                    }
                    DtAllocate1 = DtData1;
                }
                else
                {
                    InnerDataDelNew(DtData1);
                    int count = GrdReqItem.RowCount;
                    for (int i = 0; i < GrdReqItem.RowCount - 1; i++)
                    {
                        String com = TxtLocationCode.Text + txtReqNo.Text + "/" + txtAccyr.Text;
                        DRow1 = DtData1.NewRow();
                        // int Count = GridMatReq.CurrentCell.RowIndex + 1;
                        DRow1["RequestNo"] = com;
                        DRow1["JobCardNo"] = Convert.ToString(GridMatReq.CurrentRow.Cells[0].Value);
                        DRow1["FGCode"] = Convert.ToString(GridMatReq.CurrentRow.Cells[1].Value);
                        DRow1["OperationCode"] = Convert.ToString(GridMatReq.CurrentRow.Cells[3].Value);
                        DRow1["MaterialCode"] = Convert.ToString(GrdReqItem.Rows[i].Cells[0].Value);
                        DRow1["ReqQty"] = Convert.ToString(GrdReqItem.Rows[i].Cells[2].Value);
                        DRow1["ReworkQty"] = Convert.ToString(GridMatReq.CurrentRow.Cells[5].Value);
                        //DRow1["SINO"] = Convert.ToInt32(i + 1);
                        // DRow1["RowNo"] = Count;
                        DtData1.Rows.Add(DRow1);
                        DtAllocate1 = DtData1;
                    }
                }

                MainVisibleStatus("Enable");
                //  DtData1.Rows.Clear();
                lbldate.Visible = false;
                LblDelRow.Visible = false;
                LblDelRow.Visible = false;

                foreach (DataGridViewRow dgvrow in GridMatReq.Rows)
                {
                    GridMatReq.CurrentRow.DefaultCellStyle.BackColor = Color.YellowGreen;
                }
            }

            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnCan_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Production", "Material Request");
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    DtData1.Rows.Clear();
                    GrdReqItem.Rows.Clear();
                    GridMatReq.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    GridMatReq.Focus();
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

        private void GrdType_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdType.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdType.CurrentCell.ColumnIndex == 6)
                    {
                        SW.SetFunctionalrights("Production", "Material Request");
                        //FrmMatReq_Activated("", e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        TxtLocationCode.Text = (Convert.ToString(GrdType.CurrentRow.Cells[4].Value));
                        TxtLocationName.Text = (Convert.ToString(GrdType.CurrentRow.Cells[5].Value));
                        string sp = (Convert.ToString(GrdType.CurrentRow.Cells[0].Value));
                        string[] sps;
                        sps = sp.Split("/".ToCharArray());
                        txtReqNo.Text = sps[0].ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.Length));
                        txtAccyr.Text = sps[1];
                        DisplayHeaderTable("SelectHd", Convert.ToString(GrdType.CurrentRow.Cells[0].Value));
                        DisplayDtTable("SelectDt", Convert.ToString(GrdType.CurrentRow.Cells[0].Value));
                        DisplayInnerTable("SelectinnerDt1", Convert.ToString(GrdType.CurrentRow.Cells[0].Value));
                        tabControl1.SelectedTab = Add;
                        GrdReqItem.Focus();
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdType.CurrentCell.ColumnIndex == 7)
                    {
                        SW.SetFunctionalrights("Production", "Material Request");
                        SW.SWFormButtonStatus(this, "Delete");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        //if (SW.ChkReverseData("This Reqution No", "Tbl_ReworkMatReqHd", "RequestNo", Convert.ToString(GrdType.CurrentRow.Cells[0].Value), "", "", "Rework Material Req "))
                        //{
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DataTable dt1 = new DataTable();
                                DataTable dt2 = new DataTable();
                                DeleteDtData = BL.MaterialReworkReqselect("Delete", Convert.ToString(GrdType.CurrentRow.Cells[0].Value), "", "", "", "", "", "");
                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                if (StrDeleteErrorResult == "547")
                                {
                                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                }
                                else if (StrDeleteErrorResult == "No Error")
                                {
                                    MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    TxtSReq.Clear();
                                    FillGrid();
                                }
                                else
                                {
                                    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                }
                            }
                        //}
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

        public void DisplayHeaderTable(string FlagType, string ReqNo)
        {
            try
            {
                DataTable DtInnGRd = new DataTable();
                DtInnGRd = BL.MaterialReworkReqselect(FlagType, ReqNo, "", "", "", "", "", "");
                if (DtInnGRd.Rows.Count > 0)
                {
                    for (int i = 0; i < DtInnGRd.Rows.Count; i++)
                    {
                        TxtLocationCode.Text = DtInnGRd.Rows[i]["LocationCode"].ToString();
                        TxtLocationName.Text = SW.SWGetTblFld("LocationName", "Tbl_Location", "LocationCode", DtInnGRd.Rows[i]["LocationCode"].ToString(), "", "", "", "");

                        txtDt.Text = DtInnGRd.Rows[i]["RequestDate"].ToString();
                        txtAccyr.Text = DtInnGRd.Rows[i]["AccYear"].ToString();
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


        public void DisplayDtTable(string FlagType, string ReqNo)
        {
            try
            {
                DataTable DtGrd = new DataTable();
                DtGrd = BL.MaterialReworkReqselect(FlagType, ReqNo, "", "", "", "", "", "");
                if (DtGrd.Rows.Count > 0)
                {
                    GridMatReq.Rows.Clear();
                    for (int i = 0; i < DtGrd.Rows.Count; i++)
                    {
                        GridMatReq.Rows.Add();

                        GridMatReq.Rows[i].Cells[0].Value = DtGrd.Rows[i]["JobCardNo"].ToString();
                        GridMatReq.Rows[i].Cells[1].Value = DtGrd.Rows[i]["FGCode"].ToString();
                        GridMatReq.Rows[i].Cells[2].Value = DtGrd.Rows[i]["FGName"].ToString();
                        GridMatReq.Rows[i].Cells[5].Value = DtGrd.Rows[i]["ReworkQty"].ToString();
                        GridMatReq.Rows[i].Cells[3].Value = DtGrd.Rows[i]["OperationCode"].ToString();
                        GridMatReq.Rows[i].Cells[4].Value = DtGrd.Rows[i]["OperationName"].ToString();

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

        public void DisplayInnerTable(string FlagType, string ReqNo)
        {
            try
            {
                DtData1 = BL.MaterialReworkReqselect(FlagType, ReqNo, "", "", "", "", "", "");
                for (int i = 0; i < DtData1.Rows.Count; i++)
                {
                    GrdReqItem.Rows.Add();

                    GrdReqItem.Rows[i].Cells[0].Value = DtData1.Rows[i]["MaterialCode"].ToString();
                    GrdReqItem.Rows[i].Cells[1].Value = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DtData1.Rows[i]["MaterialCode"].ToString());
                    GrdReqItem.Rows[i].Cells[2].Value = DtData1.Rows[i]["ReqQty"].ToString();

                    //GrdReqItem.Rows[i].Cells[0].Value = FrmView.listvar;
                    //GrdReqItem.Rows[i].Cells[1].Value = FrmView.ListSubVar;
                    //GrdReqItem.Rows[i].Cells[2].Value = SW.SWGet_Name("CustomerPartNo", "ViwItemAllDetails", "ItemCode", FrmView.listvar);
                    //GrdReqItem.Rows[i].Cells[3].Value = SW.SWGet_Name("UOM", "Tbl_ReWorkStock", "PartCode", FrmView.listvar);
                    //GrdReqItem.Rows[i].Cells[4].Value = TxtReworkQty.Text;
                    //GrdReqItem.Rows[i].Cells[5].Value = TxtReworkQty.Text;
                }
                //GrdReqItem 
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridMatReq_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                int status = 0;
                if (GridMatReq.CurrentRow.Cells[0].Value != null)
                {
                    if (GridMatReq.CurrentCell.ColumnIndex == 6)
                    {

                        bool Flag = true;
                        MainVisibleStatus("Disable");
                        LblHp.Visible = true;
                        label6.Visible = true;
                        TxtJobCardNo.Text = (Convert.ToString(GridMatReq.CurrentRow.Cells[0].Value));
                        TxtJobCardDate.Text = (Convert.ToString(GridMatReq.CurrentRow.Cells[1].Value));
                        txtoperationcode.Text = (Convert.ToString(GridMatReq.CurrentRow.Cells[3].Value));
                        TxtItemCode.Text = (Convert.ToString(GridMatReq.CurrentRow.Cells[3].Value));
                        TxtItemName.Text = (Convert.ToString(GridMatReq.CurrentRow.Cells[2].Value));
                        TxtReworkQty.Text = (Convert.ToString(GridMatReq.CurrentRow.Cells[5].Value));
                        LBLHELP1.Visible = true;
                      
                         //DtData1 = BL.MaterialReworkReqselect("SelectinnerDt1", Convert.ToString(GrdType.CurrentRow.Cells[0].Value), "", "", "", "", "", "");


                        //var DtData = from row in DtData1.AsEnumerable()
                        //             where ((row.Field<string>("JobcardNo") == Convert.ToString(GridMatReq.CurrentRow.Cells[0].Value))
                        //   && (row.Field<string>("FGCode") == Convert.ToString(GridMatReq.CurrentRow.Cells[1].Value))
                        //   && (row.Field<string>("OperationCode") == Convert.ToString(GridMatReq.CurrentRow.Cells[3].Value)))
                        //             select row;

                        //if (DtData.Any())
                        //{
                        //    Flag = false;
                        //}

                        //if (DtData1.Rows.Count >= 1 && Flag == false)
                        //{
                        //    FillInnerGrid(DtData1, "DtData1");
                        //}



                        if (DtData1.Rows.Count >= 1)
                        {
                            FillInnerGrid(DtData1, "DtData1");
                        }

                        else
                        {
                            FillInnerGridNew(DtData1, "DtData1");
                        }

                        MainVisibleStatus("Disable");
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


        private void GridMatReq_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {

                if (GridMatReq.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("Rework");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ReworkMaterialRequest");
                    FrmV.Show(this);
                }

            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {

            try
            {
                TxtSReq.Clear();
                TxtSItemName.Clear();
                TxtSLocCode.Clear();
                TxtSLocName.Clear();
                TxtSJobInitiation.Clear();
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                FillGrid();
                TxtSReq.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSLocCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SLocation");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ReworkMaterialRequest");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSLocCode_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSLocName, LblEdit, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSLocCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ReworkMaterialRequest");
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

        private void TxtSLocCode_KeyPress(object sender, KeyPressEventArgs e)
        {

            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ReworkMaterialRequest");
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

        private void TxtSLocCode_Leave(object sender, EventArgs e)
        {
            LblEdit.Visible = false;
        }

        private void TxtSLocCode_TextChanged(object sender, EventArgs e)
        {
            FillGrid();
        }

        private void TxtSJobInitiation_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("JobCard");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ReworkMaterialRequest");
                FrmV.ShowDialog(this);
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
            FillGrid();
        }

        private void TxtSReq_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("RequestNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ReworkMaterialRequest");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSReq_TextChanged(object sender, EventArgs e)
        {
            FillGrid();
        }

        private void TxtSItemName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("FGCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ReworkMaterialRequest");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtSItemName_TextChanged(object sender, EventArgs e)
        {
            FillGrid();
        }

       



    }
}
