using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.IO;

namespace SWOT_MFG
{
    public partial class FrmOrderReviewCheckList : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult, TmpInc,IncNo, ErrorResult;
       
        int _intIncNo;
        DataTable dt = new DataTable();
        DataSet dt1 = new DataSet();
        SqlConnection con;
        SqlCommand cmd;
        SqlDataReader TheReader;
        String FilePath = "";


        public FrmOrderReviewCheckList()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            TxtPreparedBy.Text = MdlAuto.StrUserName;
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

        private void FrmOrderReviewCheckList_Load(object sender, EventArgs e)
        {
            try
            {

                FillGrid();
                CodeGen();
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }
        private void CodeGen()
        {
            TxtDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
            //TxtUnit.Text = MdlAuto.StrLoginUnit;
            string str1;
            string TmpStr;
            SqlConnection con;
            con = SW.SwotConnection();
            DataSet DS = new DataSet();
            str1 = "select MAX(IncNo) IncNo from Tbl_OrderReview  where AccYear='" + MdlAuto.StrAccYear + "'";
            SqlDataAdapter SDA = new SqlDataAdapter(str1, con);
            SDA.Fill(DS, "Tbl_OrderReview");
            if (DS.Tables[0].Rows.Count > 0)
            {
                TmpStr = DS.Tables[0].Rows[0]["IncNo"].ToString();
                if (TmpStr == "0" || TmpStr == "" || TmpStr == null)
                {
                    TmpInc = "00001";
                    String MatNo = TmpInc;
                    TxtEntryNo.Text = MatNo.ToString();
                }
                else
                {
                    TmpInc = Convert.ToString(string.Format("{0:D5}", Convert.ToInt64(TmpStr) + 1));
                    String MatNo1 = TmpInc.ToString();
                    TxtEntryNo.Text = MatNo1.ToString();
                }
            }
            con.Close();
        }

        private void FrmOrderReviewCheckList_KeyPress(object sender, KeyPressEventArgs e)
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
        private void ChangeRecord(String StrAction)
        {
            try
            {
                String FlagType = "";
                if (StrAction == "Save")
                {
                    FlagType = "Insert";
                    InsertTable(FlagType);               
                }
                else if (StrAction == "Update")
                {
                    FlagType = "Update";
                    InsertTable(FlagType);
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void InsertTable(string FlagType)
        {
            if (StrAction == "Save")
            {
                CodeGen();
            }
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
           
            String com = TxtEntryNo.Text;
            DataRow DRow = null;

            DtInsert = BL.InsertOrderReview(TxtLocationCode.Text, TxtEntryNo.Text + '/' + TxtAccYear.Text, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), TmpInc, TxtAccYear.Text, TxtCustomerCode.Text, TxtCustPoNo.Text,
            TxtPoDate.Text, TxtIdentification.Text, CmbSupplied.Text, CmbTest.Text, CmbQuotedRate.Text, CmbDelivery.Text, CmbMode.Text, TxtContactPerson.Text, CmbReg.Text,
            TxtDetails.Text, CmbPacking.Text, TxtRemarks.Text, MdlAuto.StrUserName, TxtDate.Text, FlagType, TxtPreparedBy.Text, TxtApprovedBy.Text, TxtPartNo.Text);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                //GrdAssesCon.Rows.Clear();
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                CodeGen();
                TxtPreparedBy.Text = MdlAuto.StrUserName;
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "EntryNo":
                        SW.SWComSearch("select distinct EntryNo,EntryDate from Tbl_OrderReview", "EntryNo", "EntryNo", "", this, "", "EntryNo", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Part":
                        SW.SWComSearch("select distinct PartNo,PartName,CustomerCode,CustomerName from Tbl_NPDRiskHd where PartNo not in (select distinct a.PartNo from Tbl_OrderReview a where partNo=a.PartNo)", "Part", "PartNo", "PartName", this, "where", "Part No", "Part Name", "Asc", "CustomerCode", "Customer Code", "CustomerName", "Customer Name", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Location":
                        SW.SWComSearch("select distinct LocationCode,LocationName from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "WONO":
                        SW.SWComSearch("select distinct a.WoNo,a.WoDate from Tbl_CustPo1Hd a,Tbl_CustPo1Dt b where a.WoNo=b.WoNo and PartName='" + TxtPartName.Text + "' and a.WoNo not in (select distinct c.CustPoNo from Tbl_OrderReview c where a.WoNo=c.CustPoNo)", "WONO", "a.WoNo", "a.WoDate", this, "where", "WoNo", "Wo Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "ApprovedBy":
                        SW.SWComSearch("select distinct EmployeeCode,EmployeeName from Tbl_EmployeeMaster ", "ApprovedBy", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;


                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString());
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {


                case "EntryNo":
                    TxtSEntryNo.Text = FrmView.listvar;
                    break;

                case "Location":
                    TxtLocationCode.Text = FrmView.listvar;
                    TxtLocationName.Text = FrmView.ListSubVar;
                    break;

                case "Part":
                    TxtPartNo.Text = FrmView.listvar;
                    TxtPartName.Text = FrmView.ListSubVar;
                    TxtCustomerCode.Text = FrmView.ListSubVar1;
                    TxtCustomerName.Text = FrmView.ListSubVar2;
                    break;

                case "WONO":
                    TxtCustPoNo.Text = FrmView.listvar;
                    break;

                case "ApprovedBy":
                    TxtApprovedBy.Text = FrmView.ListSubVar;
                    //TxtCustomerName.Text = FrmView.ListSubVar;
                    break;
            }
        }

        public void DisplayHeaderTable(String EntryNo, String FlagType)
        {
            try
            {
                DataSet DS = new DataSet();
                DS = BL.SelectOrderReview(EntryNo, "SelectHd");


                if (DS.Tables[0].Rows.Count > 0)
                {
                    TxtLocationCode.Text = DS.Tables[0].Rows[0]["LocationCode"].ToString();
                    TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                    TxtPartNo.Text = DS.Tables[0].Rows[0]["PartNo"].ToString();
                    TxtPartName.Text = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", TxtPartNo.Text);
                    TxtCustomerCode.Text = DS.Tables[0].Rows[0]["CustName"].ToString();
                    TxtCustPoNo.Text = DS.Tables[0].Rows[0]["CustPoNo"].ToString();
                    TxtIdentification.Text = DS.Tables[0].Rows[0]["Identification"].ToString();
                    CmbSupplied.Text = DS.Tables[0].Rows[0]["SupbyCust"].ToString();
                    CmbTest.Text = DS.Tables[0].Rows[0]["TestCertificate"].ToString();
                    CmbQuotedRate.Text = DS.Tables[0].Rows[0]["QuotedRate"].ToString();
                    CmbDelivery.Text = DS.Tables[0].Rows[0]["DeliverySchedule"].ToString();
                    CmbMode.Text = DS.Tables[0].Rows[0]["ModeOfDelivery"].ToString();
                    TxtContactPerson.Text = DS.Tables[0].Rows[0]["ContactPerson"].ToString();
                    CmbReg.Text = DS.Tables[0].Rows[0]["StatuatoryRegReq"].ToString();
                    TxtDetails.Text = DS.Tables[0].Rows[0]["SpecifyDetails"].ToString();
                    CmbPacking.Text = DS.Tables[0].Rows[0]["PakingReq"].ToString();
                    TxtRemarks.Text = DS.Tables[0].Rows[0]["Remarks"].ToString();
                    TxtPreparedBy.Text = DS.Tables[0].Rows[0]["PreparedBy"].ToString();
                    TxtApprovedBy.Text = DS.Tables[0].Rows[0]["ApprovedBy"].ToString();
                    if (Convert.ToString(DS.Tables[0].Rows[0]["ProdOrderedDate"].ToString()) == "")
                    {
                        TxtPoDate.Text = "";
                    }
                    else
                    {
                        TxtPoDate.Text = (Convert.ToDateTime(DS.Tables[0].Rows[0]["ProdOrderedDate"]).ToString("dd/MM/yyyy"));

                    }

                    if (Convert.ToString(DS.Tables[0].Rows[0]["Date"].ToString()) == "")
                    {
                        TxtDate.Text = "";
                    }
                    else
                    {
                        TxtDate.Text = (Convert.ToDateTime(DS.Tables[0].Rows[0]["Date"]).ToString("dd/MM/yyyy"));

                    }



                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FillGrid()
        {
            GrdOrderReveiw.Rows.Count = 1;
            DataSet DS = new DataSet();
            DS = BL.SelectOrderReview("", "Fill");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdOrderReveiw.Rows.Add();
                    GrdOrderReveiw[i + 1, 1] = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                    GrdOrderReveiw[i + 1, 2] = DS.Tables[0].Rows[i]["CustName"].ToString();
                    GrdOrderReveiw[i + 1, 3] = DS.Tables[0].Rows[i]["CustPoNo"].ToString();
                }
            }
            SW.SWRowHeaderNoComp(GrdOrderReveiw);

        }

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtPoDate.Text = Convert.ToDateTime(TxtPoDate.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        //private void dateTimePicker2_ValueChanged(object sender, EventArgs e)
        //{
        //    try
        //    {
        //        TxtDate.Text = Convert.ToDateTime(dateTimePicker2.Text).ToString("dd/MM/yyyy");
        //    }
        //    catch (Exception ex)
        //    {
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}

        private void GrdOrderReveiw_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            //try
            //{
            //    if (Convert.ToString(GrdOrderReveiw.CurrentRow.Cells[0].Value) != "" || Convert.ToString(GrdOrderReveiw.CurrentRow.Cells[0].Value) != null)
            //    {
            //        if (GrdOrderReveiw.CurrentCell.ColumnIndex == 3)
            //        {
                        
            //            StrAction = "Update";
            //            BtnSubmit.Text = "&Update";
            //            string sp = Convert.ToString(GrdOrderReveiw.CurrentRow.Cells[0].Value);
            //            string[] sps;
            //            sps = sp.Split("/".ToCharArray());
            //            TxtEntryNo.Text = sps[0];
            //            DisplayHeaderTable(Convert.ToString(GrdOrderReveiw.CurrentRow.Cells[0].Value), "SelectHd");
            //            TbCtrlAPQP.SelectedTab = Add;
            //            SW.SWFormButtonStatus(this, "Update");
            //        }
            //        else if (GrdOrderReveiw.CurrentCell.ColumnIndex == 4)
            //        {
            //            StrAction = "Delete";

            //            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
            //            {
            //                String StrDeleteErrorResult;
            //                DataTable DeleteDtData = new DataTable();
            //                DeleteDtData = BL.DeleteOrderReview(Convert.ToString(GrdOrderReveiw.CurrentRow.Cells[0].Value), "Delete");
            //                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
            //                if (StrDeleteErrorResult == "547")
            //                {
            //                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
            //                }
            //                else if (StrDeleteErrorResult == "No Error")
            //                {
            //                    MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
            //                    TxtSEntryNo.Clear();
            //                    FillGrid();
            //                }
            //                else
            //                {
            //                    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
            //                }
            //            }
            //        }
            //    }
            //}
            ////}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtSEntryNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (TxtSEntryNo.Text != "")
                    {
                        DataSet DS = new DataSet();
                        DS = BL.SelectOrderReview(FrmView.listvar, "SelectHd");
                        int row = DS.Tables[0].Rows.Count;
                        GrdOrderReveiw.Rows.Count = 1;
                        if (row > 0)
                        {
                            for (int i = 0; i < row; i++)
                            {
                                GrdOrderReveiw.Rows.Add();
                                GrdOrderReveiw[i + 1, 1] = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                                GrdOrderReveiw[i + 1, 2] = DS.Tables[0].Rows[i]["CustName"].ToString();
                                GrdOrderReveiw[i + 1, 3] = DS.Tables[0].Rows[i]["CustPoNo"].ToString();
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
            //SW.SWRowHeaderNo(GrdOrderReveiw);
        }

        private void TbCtrlAPQP_SelectedIndexChanged(object sender, EventArgs e)
        {
              try
            {
                if (TbCtrlAPQP.SelectedTab.Text == "Edit")
                {
                    
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    CodeGen();
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        CodeGen();
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
              SW.SWRowHeaderNoComp(GrdOrderReveiw);
        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    FrmView fv = new FrmView(this, "OrderReview");
                    fv.Show(this);
                }
                e.Handled = false;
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
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        FrmView fv = new FrmView(this, "OrderReview");
                        fv.Show(this);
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustomerCode_KeyPress(object sender, KeyPressEventArgs e)
        {
           //try
           // {
           //     if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
           //     {
           //         Callsearch("Customer");
           //         FrmView fv = new FrmView(this, "OrderReview");
           //         fv.Show(this);
           //     }
           //     e.Handled = false;
           // }
           // catch (Exception ex)
           // {
           //     System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
           //     System.Diagnostics.StackFrame sf = st.GetFrame(0);
           //     MessageBox.Show(ex.Message.ToString());
           // }
        }

        private void TxtCustomerCode_KeyDown(object sender, KeyEventArgs e)
        {
            // try
            //{
            //    if (e.KeyCode != Keys.Escape)
            //    {
            //        int keyCode = (int)Keys.F1;
            //        if ((int)e.KeyCode == keyCode)
            //        {
            //            Callsearch("Customer");
            //            FrmView fv = new FrmView(this, "OrderReview");
            //            fv.Show(this);
            //        }
            //        else
            //        {
            //            e.SuppressKeyPress = false;
            //            e.Handled = true;
            //        }
            //    }
            //    e.Handled = true;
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
                if(TxtLocationCode.Text =="")
                {
                    MessageBox.Show("LocationCode should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtLocationCode.Focus();
                    return;
                }
                if (TxtCustPoNo.Text == "")
                {
                    MessageBox.Show("CustPoNo should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtCustPoNo.Focus();
                    return;
                }
                //if (SW.ValidateForm(this))
                {
                    //if (SW.SWGridValidate(GrdAssesCon))
                    //{
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                        }
                    }
                }
            //}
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
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    
                    SW.SWCntrlsClear(this);
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    
                    FillGrid();
                    CodeGen();
                    TxtPreparedBy.Text = MdlAuto.StrUserName;
                }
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
                TxtSEntryNo.Clear();
                FillGrid();
                TxtSEntryNo.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
            SW.SWRowHeaderNoComp(GrdOrderReveiw);
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OrderReview");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustomerCode_DoubleClick(object sender, EventArgs e)
        {
            //try
            //{
            //    Callsearch("Customer");
            //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OrderReview");
            //    FrmV.ShowDialog(this);
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtSEntryNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("EntryNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OrderReview");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdOrderReveiw_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                if (GrdOrderReveiw.MouseRow > 0)
                {
                    int CurrentRow = GrdOrderReveiw.Row;
                    if (CurrentRow >= 1)
                    {
                        if (Convert.ToString(GrdOrderReveiw[CurrentRow, 1]) != "" || Convert.ToString(GrdOrderReveiw[CurrentRow, 1]) != null)
                        {
                            if (GrdOrderReveiw.ColSel == 5)
                            {
                                SW.SetFunctionalrights("NPD", "Order Review");
                                //  MonthlySchedule_Activated("", e);
                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                string sp = Convert.ToString(GrdOrderReveiw[CurrentRow, 1]);
                                string[] sps;
                                sps = sp.Split("/".ToCharArray());
                                TxtEntryNo.Text = Convert.ToString(GrdOrderReveiw[CurrentRow, 1]).Substring(sps[0].Length - 5, 5);
                                //TxtSchAcc.Text = sps[1];
                                DisplayHeaderTable(sp, "SelectHd");


                                TbCtrlAPQP.SelectedTab = Add;

                                SW.SWFormButtonStatus(this, "Update");

                                GrdOrderReveiw.Col = 1;
                                TxtPreparedBy.Text = MdlAuto.StrUserName;
                            }
                            else if (GrdOrderReveiw.ColSel == 6)
                            {
                                SW.SetFunctionalrights("NPD", "Order Review");
                                StrAction = "Delete";
                                GrdOrderReveiw.Col = 1;
                                string SchNo = Convert.ToString(GrdOrderReveiw[CurrentRow, 1]);
                                //string TblSchNo = SW.SWGet_Name("MonthSchNo", "Tbl_SchMonthHd", "MonthSchNo", SchNo);
                                //if (SchNo == TblSchNo)
                                //{
                                //if (SW.ChkReverseData("This Schedule No", "Tbl_SchAmdHd", "MonthSchNo", Convert.ToString(GrdOrderReveiw[CurrentRow, 1]), "", "", "Schedule Amendment"))
                                //{
                                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        String StrDeleteErrorResult;
                                        DataTable DeleteDtData = new DataTable();
                                        DeleteDtData = BL.DeleteOrderReview(Convert.ToString(GrdOrderReveiw[CurrentRow, 1]), "Delete");
                                        MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                        GrdOrderReveiw.Rows.Count = 1;
                                        GrdOrderReveiw.Rows.Count = 2;
                                        SW.SWCntrlsClear(this);
                                        SW.SetFunctionalrights("NPD", "Order Review");
                                        StrAction = "Save";
                                        SW.SWFormButtonStatus(this, "Save");
                                        FillGrid();
                                        TxtPreparedBy.Text = MdlAuto.StrUserName;
                                            //int Row = GrdOrderReveiw.Row;
                                            //SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
                                            //DTP4.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));


                                    }

                                    //}
                                }
                            }

                        }
                    }
                }

            //}
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }

        private void CmbSupplied_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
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

        private void CmbTest_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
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

        private void CmbQuotedRate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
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

        private void CmbDelivery_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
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

        private void CmbMode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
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

        private void CmbReg_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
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

        private void CmbPacking_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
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

        private void TxtSEntryNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("EntryNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OrderReview");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtSEntryNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("EntryNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OrderReview");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustPoNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("WONO");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OrderReview");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustPoNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("WONO");
                        FrmView fv = new FrmView(this, "OrderReview");
                        fv.Show(this);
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Part");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OrderReview");
                FrmV.ShowDialog(this);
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
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Part");
                        FrmView fv = new FrmView(this, "OrderReview");
                        fv.Show(this);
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
                MessageBox.Show(ex.Message.ToString());
            }
        }
        
        private void TxtApprovedBy_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ApprovedBy");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OrderReview");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtApprovedBy_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ApprovedBy");
                        FrmView fv = new FrmView(this, "OrderReview");
                        fv.Show(this);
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtApprovedBy_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ApprovedBy");
                    FrmView fv = new FrmView(this, "OrderReview");
                    fv.Show(this);
                }
                e.Handled = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        }

       
    }
























