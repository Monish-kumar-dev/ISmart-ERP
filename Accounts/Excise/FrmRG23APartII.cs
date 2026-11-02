using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.OleDb;
using System.Data.SqlClient;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class FrmRG23APartII : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        int IncNo;
             
        int Count = 0;

        public FrmRG23APartII()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void FrmRG23APartII_Load(object sender, EventArgs e)
        {
            try
            {
               
                
                SW.SWGridColor(GrdRG23A1);
                SW.SWRowHeaderNo(GrdRG23A1);
                SW.SWGridColor(GrdRGA);
                SW.SWRowHeaderNo(GrdRGA);
                SW.SetFunctionalrights("Excise", "RG 23 A II");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                //FillGrid();
                
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void FrmRG23APartII_KeyPress(object sender, KeyPressEventArgs e)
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
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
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
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                //IncNo = SW.SWGetMaxCode("Tbl_RG23AHd", "IncNo", "", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, "");
                IncNo = SW.SWGetMaxCode("Tbl_RG23AHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                txtRGNo.Text = Convert.ToString(string.Format("{0:D5}", IncNo));
                TxtDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                txtAccyear.Text = Convert.ToString(SW.STGenAccYear().ToString());
            }
        }

        private void InsertTable(string FlagType)
        {
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            string com = TxtLocationCode.Text + "" + txtRGNo.Text + "/" + txtAccyear.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("RGNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("RecedDate", typeof(string)));
            DtData.Columns.Add(new DataColumn("OpBalEd", typeof(string)));
            DtData.Columns.Add(new DataColumn("OpBalCess", typeof(string)));
            DtData.Columns.Add(new DataColumn("OpShCess", typeof(string)));
            DtData.Columns.Add(new DataColumn("BillNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("BillDate", typeof(string)));
            DtData.Columns.Add(new DataColumn("SupplierName", typeof(string)));
            DtData.Columns.Add(new DataColumn("BillEd", typeof(string)));
            DtData.Columns.Add(new DataColumn("BillCess", typeof(string)));
            DtData.Columns.Add(new DataColumn("BillShCess", typeof(string)));
            DtData.Columns.Add(new DataColumn("InvNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("InvDate", typeof(string)));
            DtData.Columns.Add(new DataColumn("InvEd", typeof(string)));
            DtData.Columns.Add(new DataColumn("InvCess", typeof(string)));
            DtData.Columns.Add(new DataColumn("InvShCess", typeof(string)));
            DtData.Columns.Add(new DataColumn("FinalEd", typeof(string)));
            DtData.Columns.Add(new DataColumn("FinalCess", typeof(string)));
            DtData.Columns.Add(new DataColumn("FinalShCess", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));
            for (int i = 0; i < GrdRG23A1.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["RGNo"] = com.ToString();
                DRow["RecedDate"] = Convert.ToString(GrdRG23A1.Rows[i].Cells[0].Value);
                DRow["OpBalEd"] = Convert.ToString(GrdRG23A1.Rows[i].Cells[1].Value);
                DRow["OpBalCess"] = Convert.ToString(GrdRG23A1.Rows[i].Cells[2].Value);
                DRow["OpShCess"] = Convert.ToString(GrdRG23A1.Rows[i].Cells[3].Value);
                DRow["BillNo"] = Convert.ToString(GrdRG23A1.Rows[i].Cells[4].Value);
                DRow["BillDate"] = Convert.ToString(GrdRG23A1.Rows[i].Cells[5].Value);
                DRow["SupplierName"] = Convert.ToString(GrdRG23A1.Rows[i].Cells[6].Value);
                DRow["BillEd"] = Convert.ToString(GrdRG23A1.Rows[i].Cells[7].Value);
                DRow["BillCess"] = Convert.ToString(GrdRG23A1.Rows[i].Cells[8].Value);
                DRow["BillShCess"] = Convert.ToString(GrdRG23A1.Rows[i].Cells[9].Value);
                DRow["InvNo"] = Convert.ToString(GrdRG23A1.Rows[i].Cells[10].Value);
                DRow["InvDate"] = Convert.ToString(GrdRG23A1.Rows[i].Cells[11].Value);
                DRow["InvEd"] = Convert.ToString(GrdRG23A1.Rows[i].Cells[12].Value);
                DRow["InvCess"] = Convert.ToString(GrdRG23A1.Rows[i].Cells[13].Value);
                DRow["InvShCess"] = Convert.ToString(GrdRG23A1.Rows[i].Cells[14].Value);
                DRow["FinalEd"] = Convert.ToString(GrdRG23A1.Rows[i].Cells[15].Value);
                DRow["FinalCess"] = Convert.ToString(GrdRG23A1.Rows[i].Cells[16].Value);
                DRow["FinalShCess"] = Convert.ToString(GrdRG23A1.Rows[i].Cells[17].Value);
                DRow["SINO"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }
            DtInsert = BL.RG23A(com.ToString(), TxtDate.Text, TxtFromDt.Text, TxttoDate.Text, txtOpenEdAmt.Text,
            txtOpenCessAmt.Text, txtOpenShCessAmt.Text, TxtBillEdAmt.Text, TxtBillCessAmt.Text,
            TxtBillShCessAmt.Text, TxtInvEdAmt.Text, TxtInvCessAmt.Text, TxtInvShCessAmt.Text,
            TxtTotEdAmt.Text, TxtTotCessAmt.Text, TxtTotShCessAmt.Text, SWOT_MFG.MdlAuto.StrUserName,
            (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), IncNo, txtAccyear.Text, FlagType, DtAllocate, TxtLocationCode.Text);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                GrdRG23A1.Rows.Clear();
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Excise", "RG 23 A II");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");               
                //FillGrid();
                CodeGen();
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }
      
        private void PreviousOpening()
        {
            SqlConnection con;
            con = SW.SwotConnection();
            DataSet DS = new DataSet();
            SqlDataAdapter SDA = new SqlDataAdapter("select TotEd,TotCess,TotShCess from Tbl_RG23AHd where EntryDate in (Select MAX(EntryDate) from Tbl_RG23AHd)", con);
            SDA.Fill(DS, "Tbl_RG23AHd");
            int row = DS.Tables[0].Rows.Count;
            if (DS.Tables[0].Rows.Count > 0)
            {
                txtOpenEdAmt.Text = Convert.ToString(DS.Tables[0].Rows[row]["TotEd"].ToString());
                txtOpenCessAmt.Text = Convert.ToString(DS.Tables[0].Rows[row]["TotCess"].ToString());
                txtOpenShCessAmt.Text = Convert.ToString(DS.Tables[0].Rows[row]["TotShCess"].ToString());
            }                        
        }       

        private void textboxclear()
        {
            TxtBillEdAmt.Clear();
            TxtBillCessAmt.Clear();
            TxtBillShCessAmt.Clear();
            TxtInvEdAmt.Clear();
            TxtInvCessAmt.Clear();
            TxtInvShCessAmt.Clear();
            TxtTotEdAmt.Clear();
            TxtTotCessAmt.Clear();
            TxtTotShCessAmt.Clear();
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "RG23A":
                        SW.SWComSearch("select distinct RGNo,EntryDate,FromDate,ToDate from Tbl_RG23AHd", "RG23A", "RGNo", "EntryDate", this, "", "RG No", "Entry Date", "Desc", "FromDate", "From Date", "ToDate", "To Date", "", "", "", "", "", "", "", 0, "");
                        break;


                    case "Location":
                        SW.SWComSearch("select distinct LocationCode,LocationName from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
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
                    case "RG23A":
                        TxtSRGNo.Text = FrmView.listvar;
                        break;


                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayHeaderTable(String RGNo, String FlagType)
        {
            try
            {
                DataTable dt = new DataTable();
                dt = BL.SelectRG23A(RGNo,"SelectHd");
                if (dt.Rows.Count > 0)
                {
                    //string[] no = RGNo.Split('/');

                    //txtRGNo.Text = no[0].Substring(no[0].Length - 5, 5);
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {                     
                        if (dt.Rows[i]["FromDate"].ToString() == "")
                        {
                           TxtFromDt.Text = "";
                        }
                        else
                        {
                            TxtFromDt.Text = Convert.ToDateTime(dt.Rows[i]["FromDate"]).ToString("dd/MM/yyyy");
                        }
                        if (dt.Rows[i]["ToDate"].ToString() == "")
                        {
                            TxttoDate.Text = "";
                        }
                        else
                        {
                            TxttoDate.Text = Convert.ToDateTime(dt.Rows[i]["ToDate"]).ToString("dd/MM/yyyy");
                        }    
                        txtOpenEdAmt.Text = dt.Rows[i]["OpenEdAmt"].ToString();
                        txtOpenCessAmt.Text = dt.Rows[i]["OpenChessAmt"].ToString();
                        txtOpenShCessAmt.Text = dt.Rows[i]["OpenShCessAmt"].ToString();
                        TxtDate.Text = Convert.ToDateTime(dt.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                        TxtBillEdAmt.Text = dt.Rows[i]["BillEdTot"].ToString();
                        TxtBillCessAmt.Text = dt.Rows[i]["BillCessTot"].ToString();
                        TxtBillShCessAmt.Text = dt.Rows[i]["BillShCess"].ToString();
                        TxtInvEdAmt.Text = dt.Rows[i]["InvEdTot"].ToString();
                        TxtInvCessAmt.Text = dt.Rows[i]["InvChessTot"].ToString();
                        TxtInvShCessAmt.Text = dt.Rows[i]["InvShCessTot"].ToString();
                        TxtTotEdAmt.Text = dt.Rows[i]["TotEd"].ToString();
                        TxtTotCessAmt.Text = dt.Rows[i]["TotCess"].ToString();
                        TxtTotShCessAmt.Text = dt.Rows[i]["TotShCess"].ToString();
                        TxtLocationCode.Text = dt.Rows[i]["LocationCode"].ToString();
                        TxtLocationName.Text = SW.SWGetTblFld("LocationName", "Tbl_Location", "LocationCode", dt.Rows[i]["LocationCode"].ToString(), "", "", "", "");
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDtTable(String RGNo, String Type)
        {
            try
            {
                GrdRG23A1.Rows.Clear();

                DataTable dt = new DataTable();
                dt = BL.SelectRG23A(RGNo,"SelectDt");
                flexigridprocesss();
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count ; i++)
                    {
                        GrdRG23A1.Rows.Add();
                        GrdRG23A1.Rows[i].Cells[0].Value = Convert.ToDateTime(dt.Rows[i]["RecedDate"]).ToString("dd/MM/yyyy");
                        GrdRG23A1.Rows[i].Cells[1].Value = dt.Rows[i]["OpBalEd"].ToString();
                        GrdRG23A1.Rows[i].Cells[2].Value = dt.Rows[i]["OpBalCess"].ToString();
                        GrdRG23A1.Rows[i].Cells[3].Value = dt.Rows[i]["OpShCess"].ToString();
                        GrdRG23A1.Rows[i].Cells[4].Value = dt.Rows[i]["BillNo"].ToString();
                        string dt1;
                        dt1 = Convert.ToString(dt.Rows[i]["BillDate"].ToString());
                        if (dt.ToString() == "")
                        {
                            GrdRG23A1.Rows[i].Cells[5].Value = "";
                        }
                        else
                        {
                            GrdRG23A1.Rows[i].Cells[5].Value = Convert.ToDateTime(dt).ToString("dd/MM/yyyy");
                        }                        
                        GrdRG23A1.Rows[i].Cells[6].Value = dt.Rows[i]["SupplierName"].ToString();
                        GrdRG23A1.Rows[i].Cells[7].Value = dt.Rows[i]["BillEd"].ToString();
                        GrdRG23A1.Rows[i].Cells[8].Value = dt.Rows[i]["BillCess"].ToString();
                        GrdRG23A1.Rows[i].Cells[9].Value = dt.Rows[i]["BillShCess"].ToString();
                        GrdRG23A1.Rows[i].Cells[10].Value = dt.Rows[i]["InvNo"].ToString();
                        string dt2;
                        dt2 = Convert.ToString(dt.Rows[i]["InvDate"].ToString());
                        if (dt.ToString() == "")
                        {
                            GrdRG23A1.Rows[i].Cells[11].Value = "";
                        }
                        else
                        {
                            GrdRG23A1.Rows[i].Cells[11].Value = Convert.ToDateTime(dt).ToString("dd/MM/yyyy");
                        }                       
                        GrdRG23A1.Rows[i].Cells[12].Value = dt.Rows[i]["InvEd"].ToString();
                        GrdRG23A1.Rows[i].Cells[13].Value = dt.Rows[i]["InvCess"].ToString();
                        GrdRG23A1.Rows[i].Cells[14].Value = dt.Rows[i]["InvShCess"].ToString();
                        GrdRG23A1.Rows[i].Cells[15].Value = dt.Rows[i]["FinalEd"].ToString();
                        GrdRG23A1.Rows[i].Cells[16].Value = dt.Rows[i]["FinalCess"].ToString();
                        GrdRG23A1.Rows[i].Cells[17].Value = dt.Rows[i]["FinalShCess"].ToString();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtRGNo_Validated(object sender, EventArgs e)
        {
            try
            {
                if (txtRGNo.Text != "")
                {
                    if (StrAction == "&Submit")
                    {
                        if (SW.ChkRepeatData("Tbl_RG23AHd", "RGNo", txtRGNo.Text) == false)
                        {
                            txtRGNo.Text = "";
                            txtRGNo.Focus();
                        }
                    }
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtDate_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(LblS2, LblDate, 0);
                LblDate.Visible = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtDate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtDate);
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDate_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtDate.Text.Length < 10)
                {
                    SW.IsDate(TxtDate.Text);
                    TxtDate.Clear();
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtDate_Validated(object sender, EventArgs e)
        {
            try
            {
                SW.IsDate(TxtDate.Text);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFromDt_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtFromDt);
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFromDt_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtFromDt.Text.Length < 10)
                {
                    SW.IsDate(TxtFromDt.Text);
                    TxtFromDt.Clear();
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtFromDt.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxttoDate_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(DTP3, LblDate, 0);
                LblDate.Visible = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxttoDate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxttoDate);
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxttoDate_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxttoDate.Text != "")
                {
                    if (TxttoDate.Text.Length < 10)
                    {
                        SW.IsDate(TxttoDate.Text);
                        TxttoDate.Clear();
                        TxttoDate.Focus();
                    }
                    else
                    {
                        if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFromDt.Text), Convert.ToDateTime(TxttoDate.Text), "From Date") == false)
                        {
                            TxttoDate.Text = "";
                            TxttoDate.Focus();
                        }
                    }
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void DTP3_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxttoDate.Text = Convert.ToDateTime(DTP3.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtOpenEdAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(txtOpenEdAmt.Text, e);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void txtOpenCessAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(txtOpenCessAmt.Text, e);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void txtOpenShCessAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(txtOpenShCessAmt.Text, e);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtBillEdAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtBillCessAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtBillShCessAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtInvEdAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtInvCessAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtInvShCessAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtTotEdAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtTotCessAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtTotShCessAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtBillEdAmt_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtBillCessAmt_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtBillShCessAmt_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtInvEdAmt_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtInvCessAmt_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtInvShCessAmt_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtTotEdAmt_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtTotCessAmt_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtTotShCessAmt_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void GrdRG23A_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdRG23A1.CurrentRow.Cells[0].Value) == "" || GrdRG23A1.CurrentRow.Cells[0].Value == null)
                {
                    if (GrdRG23A1.RowCount > 1)
                    {
                        LblDelRow.Visible = true;
                    }
                    else
                    {
                        LblDelRow.Visible = false;
                    }
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void SubTotal(DataTable dt)
        {
            Double _TotEDAmt, _TotCessAmt, _TotSHcessAmt, _TotInvEDAmt, _TotInvCessAmt, _TotInvSHcessAmt, _GridAmtEd, _GridAmtCess, _GridAmtShcess, _GridInvEd, _GridInvCess, _GridInvShcess;
            _TotEDAmt = 0; _TotCessAmt = 0; _TotSHcessAmt = 0; _TotInvEDAmt = 0; _TotInvCessAmt = 0; _TotInvSHcessAmt = 0;
            _GridAmtEd = 0; _GridAmtCess = 0; _GridAmtShcess = 0; _GridInvEd = 0; _GridInvCess = 0; _GridInvShcess = 0;

            for (int i = 0; i < dt.Rows .Count  - 1; i++)
            {
              //  EdTot = (Convert.ToDouble(TxtBillEdAmt.Text) + Convert.ToDouble(txtOpenEdAmt.Text) - Convert.ToDouble(TxtInvEdAmt.Text));
              
                //_GridAmtEd = Convert.ToDouble(GrdRG23A.Rows[i].Cells[7].Value);
              //  _TotEDAmt = _TotEDAmt + _GridAmtEd;
                if (dt.Rows[i]["InvoiceNo"].ToString() == "")
                {
               _TotEDAmt = _TotEDAmt + Convert.ToDouble(dt.Rows[i]["BillAmount"].ToString());//bill sum
                }
                //_GridAmtCess = Convert.ToDouble(GrdRG23A.Rows[i].Cells[8].Value);
                //_TotCessAmt = _TotCessAmt + _GridAmtCess;

                //_GridAmtShcess = Convert.ToDouble(GrdRG23A.Rows[i].Cells[9].Value);
                //_TotSHcessAmt = _TotSHcessAmt + _GridAmtShcess;

                //_GridInvEd = Convert.ToDouble(GrdRG23A.Rows[i].Cells[12].Value);
                if (dt.Rows[i]["InvoiceNo"].ToString() != "")
                {
                    _TotInvEDAmt = _TotInvEDAmt + Convert.ToDouble(dt.Rows[i]["ServiceTaxAmt"].ToString());
                }
                //_GridInvCess = Convert.ToDouble(GrdRG23A.Rows[i].Cells[13].Value);
                //_TotInvCessAmt = _TotInvCessAmt + _GridInvCess;

                //_GridInvShcess = Convert.ToDouble(GrdRG23A.Rows[i].Cells[14].Value);
                //_TotInvSHcessAmt = _TotInvSHcessAmt + _GridInvShcess;
            }
            TxtBillEdAmt.Text = _TotEDAmt.ToString();
            TxtBillCessAmt.Text = _TotCessAmt.ToString();
            TxtBillShCessAmt.Text = _TotSHcessAmt.ToString();
            TxtInvEdAmt.Text = Convert.ToString(SW.STRndFormatNo(_TotInvEDAmt,2));
            TxtInvCessAmt.Text = _TotInvCessAmt.ToString();
            TxtInvShCessAmt.Text = _TotInvSHcessAmt.ToString();
            double EdTot, CessTot, ShTot;
            if (txtOpenEdAmt.Text == "") txtOpenEdAmt.Text = "0";
            if (txtOpenCessAmt.Text == "") txtOpenCessAmt.Text = "0";
            if (txtOpenShCessAmt.Text == "") txtOpenShCessAmt.Text = "0";
            EdTot = (Convert.ToDouble(TxtBillEdAmt.Text) + Convert.ToDouble(txtOpenEdAmt.Text) - Convert.ToDouble(TxtInvEdAmt.Text));
            TxtTotEdAmt.Text = Convert.ToString(SW.STRndFormatNo(EdTot, 2));
            CessTot = (Convert.ToDouble(TxtBillCessAmt.Text) + Convert.ToDouble(txtOpenCessAmt.Text) - Convert.ToDouble(TxtInvCessAmt.Text));
            TxtTotCessAmt.Text = Convert.ToString(SW.STRndFormatNo(CessTot, 2));
            ShTot = (Convert.ToDouble(TxtBillShCessAmt.Text) + Convert.ToDouble(txtOpenShCessAmt.Text) - Convert.ToDouble(TxtInvShCessAmt.Text));
            TxtTotShCessAmt.Text = Convert.ToString(SW.STRndFormatNo(ShTot, 2));
        }

        private void GrdRG23A_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdRG23A1.CurrentRow.Cells[0].Value) == "" || GrdRG23A1.CurrentRow.Cells[0].Value == null)
                {
                    if (GrdRG23A1.RowCount > 1)
                    {
                        LblDelRow.Visible = true;
                    }
                    else
                    {
                        LblDelRow.Visible = false;
                    }
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void GrdRG23A_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {               
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdRG23A1, 0, 13);
                }
                if (e.KeyCode == Keys.F2)
                {
                    if (GrdRG23A1.RowCount > 1)
                    {
                        if (Convert.ToString(GrdRG23A1.CurrentRow.Cells[0].Value) == "" || GrdRG23A1.CurrentRow.Cells[0].Value == null)
                        {
                            SW.STRowDelete(GrdRG23A1);
                        }
                    }
                }               
                SW.SWRowHeaderNo(GrdRG23A1);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void GrdRG23A_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdRG23A1);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }
        public void flexigridprocesss()
        {
            try
            {
                if (TxtFromDt.Text != "")
                {
                    if (TxttoDate.Text != "")
                    {
                        Double OpEdAmt, OpCessAmt, OpShCessAmt, BillEd, Invamt, BillCess, BillShCess, BalEd, BalCess, BalShCess;
                        BalEd = 0; BillEd = 0;
                        DataTable DS = new DataTable();

                        DS = BL.RG23AProcess(TxtFromDt.Text, TxttoDate.Text);

                        if (DS.Rows.Count > 0)
                        {
                            GrdRG23A.Rows.Count = 6;
                            GrdRG23A.Rows.Fixed = 6;
                            GrdRG23A.Cols.Count = 26;
                            // allow merging (that's the whole point)

                            //set merging, dragging and freezing permissions
                            GrdRG23A.AllowMerging = AllowMergingEnum.RestrictCols;
                            GrdRG23A.AllowDragging = AllowDraggingEnum.Both;
                            GrdRG23A.AllowFreezing = AllowFreezingEnum.Both;



                            for (int i = 0; i < GrdRG23A.Cols.Count; i++)
                                GrdRG23A[0, i] = "ISMART  " + SW.AccountYear().ToString();
                            for (int i = 0; i < GrdRG23A.Cols.Count; i++)
                                GrdRG23A[1, i] = Convert.ToDateTime(TxtFromDt.Text).ToString("dd / MMM / yyyy") + " to " + Convert.ToDateTime(TxttoDate.Text).ToString("dd / MMM / yyyy");
                            for (int i = 0; i < GrdRG23A.Cols.Count; i++)
                                GrdRG23A[2, i] = "FORM R.G. - 23 A PART - II ENTRY BOOK OF DUTY CREDIT  " + SW.AccountYear().ToString();

                            GrdRG23A[3, 0] = "SLNo";
                            // GrdRG23A[4, 0] = "SLNo";
                            GrdRG23A[3, 1] = "RecdDate";
                            // GrdRG23A[4, 1] = "Date";
                            GrdRG23A[3, 2] = "Opening Balance of Duty in credit";
                            GrdRG23A[3, 3] = "Opening Balance of Duty in credit";
                            GrdRG23A[3, 4] = "Opening Balance of Duty in credit";
                            GrdRG23A[4, 2] = "Basic Excise duty & additional Duty of Customs equivalent to basic Excise Duty";
                            GrdRG23A[4, 3] = "Edu.     Cess";
                            GrdRG23A[4, 4] = "Other Duties (Specify) H.Edu.Cess";

                            GrdRG23A[3, 5] = "Fresh Credit Allowed (4 to 6)";
                            GrdRG23A[3, 6] = "Fresh Credit Allowed (4 to 6)";
                            GrdRG23A[3, 7] = "Fresh Credit Allowed (4 to 6)";
                            GrdRG23A[3, 8] = "Fresh Credit Allowed (4 to 6)";
                            GrdRG23A[4, 5] = "A.R.I./Invoice other approved document bill of Entry No.and date";
                            GrdRG23A[4, 6] = "Regn.No.of Supplier";
                            GrdRG23A[4, 7] = "Range/Division Customs House from where received";
                            GrdRG23A[4, 8] = "Folio & Entry No.in       Part-1";

                            GrdRG23A[3, 9] = "Assessable Value of Inputs";

                            GrdRG23A[3, 10] = "Fresh Credit Allowed (8) Amount of duty credited";
                            GrdRG23A[3, 11] = "Fresh Credit Allowed (8) Amount of duty credited";
                            GrdRG23A[3, 12] = "Fresh Credit Allowed (8) Amount of duty credited";
                            GrdRG23A[4, 10] = "Basic            Excise duty & Additional Duty of Customes equivalent to Basic Excise Duty";
                            GrdRG23A[4, 11] = "Edu. Cess";
                            GrdRG23A[4, 12] = "Other Duties (Specify) H.Edu.Cess";
                            GrdRG23A[3, 13] = "Total credit available (3)+(8)";
                            GrdRG23A[3, 14] = "Total credit available (3)+(8)";
                            GrdRG23A[3, 15] = "Total credit available (3)+(8)";
                            GrdRG23A[4, 13] = "Basic Excise duty & additional Duty of Customs equivalent to basic Excise Duty";
                            GrdRG23A[4, 14] = "Edu.     Cess";
                            GrdRG23A[4, 15] = "Other Duties (Specify) H.Edu.Cess";

                            GrdRG23A[3, 16] = "Debit (10 to 12)";
                            GrdRG23A[3, 17] = "Debit (10 to 12)";
                            GrdRG23A[3, 18] = "Debit (10 to 12)";
                            GrdRG23A[3, 19] = "Debit (10 to 12)";
                            GrdRG23A[3, 20] = "Debit (10 to 12)";
                            GrdRG23A[3, 21] = "Debit (10 to 12)";

                            GrdRG23A[4, 16] = "Invoice other approved document bill of Entry No.and date";
                            GrdRG23A[4, 17] = "CET Sub-heading";
                            GrdRG23A[4, 18] = "Regn.No.of Buyer";
                            GrdRG23A[4, 19] = "Basic Excise duty ";
                            GrdRG23A[4, 20] = "Edu. Cess";
                            GrdRG23A[4, 21] = "Other Duties (Specify) H.Edu.Cess";

                            GrdRG23A[3, 22] = "Balance of Credit";
                            GrdRG23A[3, 23] = "Balance of Credit";
                            GrdRG23A[3, 24] = "Balance of Credit";


                            GrdRG23A[4, 22] = "Basic Excise duty & Additional Duty of Customes equivalent to Basic Excise Duty";
                            GrdRG23A[4, 23] = "Edu. Cess";
                            GrdRG23A[4, 24] = "Other Duties (Specify) H.Edu.Cess";

                            GrdRG23A[3, 25] = "Remarks";
                            //GrdRG23A[3, 2] = "Bal.Cenvat";
                            //GrdRG23A[4, 2] = "Description Of Inputs Received";
                            //GrdRG23A[3, 3] = "BillNo";
                            ////GrdRG23A[4, 3] = "Received Quantity";
                            //GrdRG23A[3, 4] = "BillDate";
                            ////GrdRG23A[4, 4] = "Particulars Of GPI / ARI Bill Of Enrty / No. And Other Approved Document";
                            //GrdRG23A[3, 5] = "Supplier Name";
                            //// GrdRG23A[4, 5] = "Name And Address Of The Manufacturer / Importer / Stock -yard  From Whom The Inputs Received";
                            //GrdRG23A[3, 6] = "Cenvat";
                            // GrdRG23A[4, 6] = "Assessee Code";
                            //GrdRG23A[3, 7] = "InvoiceNo";
                            ////GrdRG23A[4, 7] = "Range And Division/Custom House From Whose Jurisdiction The Inputs Reveived";
                            //GrdRG23A[3, 8] = "Invoice Date";
                            // GrdRG23A[3, 9] = "Cenvat";
                            //GrdRG23A[3, 10] = "Bal.Cenvat";
                            //GrdRG23A[4, 11] = "Remarks";


                            GrdRG23A[5, 0] = "[1]";//1
                            GrdRG23A[5, 1] = "[2]";//2
                            GrdRG23A[5, 2] = "[3(A)]";//3
                            GrdRG23A[5, 3] = "[3(B)]";//4
                            GrdRG23A[5, 4] = "[3(C)]";//5
                            GrdRG23A[5, 5] = "[4(A)]";//6
                            GrdRG23A[5, 6] = "[4(B)]";//7
                            GrdRG23A[5, 7] = "[5]";//8
                            GrdRG23A[5, 8] = "[6]";//9
                            GrdRG23A[5, 9] = "[7]";//10
                            GrdRG23A[5, 10] = "[8(A)]";//11
                            GrdRG23A[5, 11] = "[8(B)]";//12
                            GrdRG23A[5, 12] = "[8(C)]";//13
                            GrdRG23A[5, 13] = "[9(A)]";//14
                            GrdRG23A[5, 14] = "[9(B)]";//15
                            GrdRG23A[5, 15] = "[9(C)]";//16
                            GrdRG23A[5, 16] = "[10(A)]";//17
                            GrdRG23A[5, 17] = "[10(B)]";//18
                            GrdRG23A[5, 18] = "[10(C)]";//19
                            GrdRG23A[5, 19] = "[11]";//20
                            GrdRG23A[5, 20] = "[12(A)]";//21
                            GrdRG23A[5, 21] = "[12(B)]";//22
                            GrdRG23A[5, 22] = "[13(A)]";//23
                            GrdRG23A[5, 23] = "[13(B)]";//24
                            GrdRG23A[5, 24] = "[13(C)]";//25


                            GrdRG23A.Rows[0].AllowMerging = true;
                            GrdRG23A.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                            GrdRG23A.Rows[1].AllowMerging = true;
                            GrdRG23A.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                            GrdRG23A.Rows[2].AllowMerging = true;
                            GrdRG23A.Rows[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                            GrdRG23A.Rows[3].AllowMerging = true;
                            GrdRG23A.Rows[3].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                            GrdRG23A.Rows[4].AllowMerging = true;
                            GrdRG23A.Rows[4].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                            GrdRG23A.Cols[0].AllowMerging = true;
                            GrdRG23A.Cols[1].AllowMerging = true;
                            GrdRG23A.Cols[2].AllowMerging = true;
                            GrdRG23A.Cols[3].AllowMerging = true;
                            GrdRG23A.Cols[4].AllowMerging = true;
                            GrdRG23A.Cols[5].AllowMerging = true;
                            GrdRG23A.Cols[6].AllowMerging = true;
                            GrdRG23A.Cols[7].AllowMerging = true;
                            GrdRG23A.Cols[10].AllowMerging = true;
                            GrdRG23A.Rows[5].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

                            GrdRG23A.Styles[CellStyleEnum.Normal].WordWrap = true;
                            GrdRG23A.AllowResizing = AllowResizingEnum.Rows;
                            GrdRG23A.AutoSizeRows();

                            CellStyle s = GrdRG23A.Styles.Add("CenterAlign");
                            s.TextAlign = TextAlignEnum.CenterCenter;
                            s = GrdRG23A.Styles.Add("WordWrap");
                            s.WordWrap = true;

                            GrdRG23A.ExtendLastCol = true;
                            //////GrdTrial.Cols[0].Width = GrdTrial.Cols.DefaultSize / 4;
                            GrdRG23A.Tree.Style = TreeStyleFlags.Simple;
                            GrdRG23A.Tree.Column = 0;


                            GrdRG23A.Cols[0].Width = 50;
                            GrdRG23A.Cols[1].Width = 100;
                            GrdRG23A.Cols[2].Width = 200;
                            GrdRG23A.Cols[3].Width = 100;
                            GrdRG23A.Cols[4].Width = 150;
                            GrdRG23A.Cols[5].Width = 200;
                            GrdRG23A.Cols[6].Width = 150;
                            GrdRG23A.Cols[7].Width = 150;
                            GrdRG23A.Cols[8].Width = 100;
                            GrdRG23A.Cols[9].Width = 100;
                            GrdRG23A.Cols[10].Width = 100;
                            GrdRG23A.Cols[11].Width = 200;
                            GrdRG23A.Cols[15].Width = 300;
                            GrdRG23A.Cols[16].Width = 300;
                            GrdRG23A.Cols[17].Width = 300;
                            GrdRG23A.Cols[18].Width = 300;
                            //GrdRG23A.Rows[3].Height = 30;
                        }
                        else
                        {
                            MessageBox.Show("No Records Found");
                            GrdRG23A.Rows.Count = 6;
                        }

                        for (int i = 0; i < DS.Rows.Count; i++)
                        {
                            GrdRG23A.Rows.Add();

                            if (txtOpenEdAmt.Text == "") txtOpenEdAmt.Text = "0";
                            if (txtOpenCessAmt.Text == "") txtOpenCessAmt.Text = "0";
                            if (txtOpenShCessAmt.Text == "") txtOpenShCessAmt.Text = "0";

                            OpEdAmt = Convert.ToDouble(txtOpenEdAmt.Text);


                            String Ed, Cess, ShCess;
                            Double dEd, dCess, dShCess;
                            Ed = DS.Rows[i]["EdAmount"].ToString();
                            dEd = Convert.ToDouble(Ed.ToString());

                            GrdRG23A[GrdRG23A.Rows.Count - 1, 1] = Convert.ToDateTime(DS.Rows[i]["VoucherDate"]).ToString("dd/MM/yyyy");
                            GrdRG23A[GrdRG23A.Rows.Count - 1, 2] = DS.Rows[i]["BillAmount"].ToString();
                            // GrdRG23A[GrdRG23A.Rows.Count - 1, 3] = DS.Rows[i]["BillNo"].ToString();
                            GrdRG23A[GrdRG23A.Rows.Count - 1, 5] = DS.Rows[i]["BillNo"].ToString() + " - " + Convert.ToDateTime(DS.Rows[i]["BillDate"]).ToString("dd/MM/yyyy");
                            // GrdRG23A[GrdRG23A.Rows.Count - 1, 5] = DS.Rows[i]["PartyName"].ToString();// +" " + dt.Rows[i]["OfficeAddress1"].ToString() + " " + dt.Rows[i]["OfficeAddress2"].ToString() + " " + dt.Rows[i]["City"].ToString() + " " + dt.Rows[i]["PinCode"].ToString();
                            // GrdRG23A[GrdRG23A.Rows.Count - 1, 6] = DS.Rows[i]["EdAmount"].ToString();
                            GrdRG23A[GrdRG23A.Rows.Count - 1, 16] = DS.Rows[i]["InvoiceNo"].ToString() + "-" + Convert.ToDateTime(DS.Rows[i]["InvoiceDate"]).ToString("dd/MM/yyyy");
                            //GrdRG23A[GrdRG23A.Rows.Count - 1, 8] = dt.Rows[i]["OpenAmount"].ToString();
                            //  GrdRG23A[GrdRG23A.Rows.Count - 1, 18] =  Convert.ToDateTime(DS.Rows[i]["InvoiceDate"]).ToString("dd/MM/yyyy") ;
                            GrdRG23A[GrdRG23A.Rows.Count - 1, 22] = DS.Rows[i]["ServiceTaxAmt"].ToString();
                            //    GrdRG23A[GrdRG23A.Rows.Count - 1, 10] = DS.Rows[i]["PartyName"].ToString();
                            //  OpEdAmt = BalEd;


                        }
                        RowHeaderNoComp(GrdRG23A);
                        SubTotal(DS);
                    }
                    else
                    {
                        MessageBox.Show("Enter TO Date", SW.strCompanyName);
                    }

                }
                else
                {
                    MessageBox.Show("Enter From Date", SW.strCompanyName);
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void datagridprocess()
        {
            try
            {
                if (TxtFromDt.Text != "")
                {
                    if (TxttoDate.Text != "")
                    {
                        Double OpEdAmt, OpCessAmt, OpShCessAmt, BillEd, Invamt, BillCess, BillShCess, BalEd, BalCess, BalShCess;
                        BalEd = 0; BillEd = 0;
                        DataTable DS = new DataTable();

                        DS = BL.RG23AProcess(TxtFromDt.Text, TxttoDate.Text);

                        if (DS.Rows.Count > 0)
                        {


                            for (int i = 0; i < DS.Rows.Count; i++)
                            {
                                GrdRG23A1.Rows.Add();
                                //  GrdRG23A.Rows.Clear();
                                if (txtOpenEdAmt.Text == "") txtOpenEdAmt.Text = "0";
                                if (txtOpenCessAmt.Text == "") txtOpenCessAmt.Text = "0";
                                if (txtOpenShCessAmt.Text == "") txtOpenShCessAmt.Text = "0";

                                OpEdAmt = Convert.ToDouble(txtOpenEdAmt.Text);


                                String Ed, Cess, ShCess;
                                Double dEd, dCess, dShCess;
                                Ed = DS.Rows[i]["EdAmount"].ToString();
                                dEd = Convert.ToDouble(Ed.ToString());

                                //if ((OpEdAmt - dEd >= 0) )
                                // {
                                // GrdRG23A.Rows.Add();
                                if (DS.Rows[i]["VoucherDate"] != DBNull.Value)
                                {

                                    //GrdRG23A.Rows[i].Cells[1].Value = OpEdAmt ;

                                    if (Convert.ToString(DS.Rows[i]["InvoiceNo"]) == "")
                                    {
                                        GrdRG23A1.Rows[i].Cells[1].Value = OpEdAmt + BalEd;

                                    }
                                    else
                                    {
                                        if (DS.Rows[i]["BillNo"].ToString() != "")
                                        {
                                            GrdRG23A1.Rows[i].Cells[1].Value = OpEdAmt + BillEd;
                                        }
                                        else
                                        {
                                            GrdRG23A1.Rows[i].Cells[1].Value = OpEdAmt + BalEd;
                                        }
                                    }
                                    GrdRG23A1.Rows[i].Cells[0].Value = Convert.ToDateTime(DS.Rows[i]["VoucherDate"]).ToString("dd/MM/yyyy");

                                    GrdRG23A1.Rows[i].Cells[4].Value = DS.Rows[i]["BillNo"].ToString();
                                    if (DS.Rows[i]["BillDate"] == DBNull.Value || Convert.ToDateTime(DS.Rows[i]["BillDate"]).ToString("dd/MM/yyyy") == "01/01/1900")
                                    {
                                        GrdRG23A1.Rows[i].Cells[5].Value = Convert.ToDateTime(DS.Rows[i]["InvoiceDate"]).ToString("dd/MM/yyyy");
                                    }
                                    else
                                    {
                                        GrdRG23A1.Rows[i].Cells[5].Value = Convert.ToDateTime(DS.Rows[i]["BillDate"]).ToString("dd/MM/yyyy");
                                    }
                                    // GrdRG23A.Rows[i].Cells[6].Value = SW.SWGet_Name("PartName", "Tbl_PurBillHd", "PartCode", DS.Tables[0].Rows[i]["PartCode"].ToString());
                                    GrdRG23A1.Rows[i].Cells[6].Value = DS.Rows[i]["PartyName"].ToString();
                                    //GrdRG23A.Rows[i].Cells[7].Value = DS.Tables[0].Rows[i]["ServiceTaxValue"].ToString();
                                    if (DS.Rows[i]["BillNo"].ToString() != "")
                                    {
                                        GrdRG23A1.Rows[i].Cells[7].Value = DS.Rows[i]["BillAmount"].ToString();
                                    }
                                    else
                                    {
                                        GrdRG23A1.Rows[i].Cells[7].Value = DS.Rows[i]["EdAmount"].ToString();
                                    }
                                    GrdRG23A1.Rows[i].Cells[10].Value = DS.Rows[i]["InvoiceNo"].ToString();
                                    if (DS.Rows[i]["InvoiceDate"] == DBNull.Value || Convert.ToDateTime(DS.Rows[i]["InvoiceDate"]).ToString("dd/MM/yyyy") == "01/01/1900")
                                    {
                                        GrdRG23A1.Rows[i].Cells[11].Value = "";
                                    }
                                    else
                                    {
                                        GrdRG23A1.Rows[i].Cells[11].Value = Convert.ToDateTime(DS.Rows[i]["InvoiceDate"]).ToString("dd/MM/yyyy");
                                    }
                                    //if (DS.Rows[i]["BillNo"].ToString() != "")
                                    //{
                                    //    GrdRG23A.Rows[i].Cells[12].Value = DS.Rows[i]["EdAmount"].ToString();
                                    //}
                                    //else
                                    //{
                                    GrdRG23A1.Rows[i].Cells[12].Value = DS.Rows[i]["BillAmount"].ToString();
                                    //}

                                    //  GrdRG23A.Rows[i].Cells[12].Value = DS.Rows[i]["EdAmount"].ToString();

                                    OpEdAmt = Convert.ToDouble(GrdRG23A1.Rows[i].Cells[1].Value);



                                    if (Convert.ToString(GrdRG23A1.Rows[i].Cells[10].Value) != "")
                                    {
                                        double bal = 0;
                                        // BillEd = Convert.ToDouble(GrdRG23A.Rows[i].Cells[12].Value);
                                        bal = Convert.ToDouble(GrdRG23A1.Rows[i].Cells[1].Value);
                                        Invamt = Convert.ToDouble(GrdRG23A1.Rows[i].Cells[12].Value);
                                        //  BalEd = OpEdAmt - BillEd;
                                        BalEd = bal - Invamt;
                                        GrdRG23A1.Rows[i].Cells[15].Value = BalEd;
                                    }
                                    else
                                    {

                                        BillEd = Convert.ToDouble(GrdRG23A1.Rows[i].Cells[7].Value);
                                        Invamt = Convert.ToDouble(GrdRG23A1.Rows[i].Cells[12].Value);
                                        if (Convert.ToString(GrdRG23A1.Rows[i].Cells[10].Value) == "")
                                        {
                                            BalEd = OpEdAmt + BillEd;
                                        }
                                        else
                                        {
                                            // BalEd = BillEd - Invamt;
                                            BalEd = BillEd;
                                        }
                                        //BalEd = OpEdAmt + BillEd;

                                    }
                                    if (DS.Rows[i]["BillNo"].ToString() != "")
                                    {
                                        GrdRG23A1.Rows[i].Cells[15].Value = BalEd;

                                    }
                                    else
                                    {
                                        if (BalEd > 0)
                                        {
                                            GrdRG23A1.Rows[i].Cells[15].Value = Convert.ToDouble(GrdRG23A1.Rows[i].Cells[15].Value) - Convert.ToDouble(GrdRG23A1.Rows[i].Cells[7].Value);
                                        }
                                        else
                                        {
                                            break;
                                        }
                                    }
                                    OpEdAmt = BalEd;

                                }
                                //}
                            }
                            SubTotal(DS);
                        }
                    }
                    else
                    {
                        MessageBox.Show("Enter To Date", SW.strCompanyName);
                    }
                }
                else
                {
                    MessageBox.Show("Enter From Date", SW.strCompanyName);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void BtnProcess_Click(object sender, EventArgs e)
        {
            flexigridprocesss();
            datagridprocess();

        }

        public void RowHeaderNoComp(C1.Win.C1FlexGrid.C1FlexGrid GV)
        {
            if (GV.Rows.Count != 0)
            {
                for (int y = 0; y < GV.Rows.Count - 6; y++)
                {
                    GV[y + 6, 0] = "" + Convert.ToString(y + 1) + "";
                }
            }
        }
        private void TxtFromDt_TextChanged(object sender, EventArgs e)
        {
            try
            {
                TxttoDate.Clear();
                GrdRG23A1.Rows.Clear();
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxttoDate_TextChanged(object sender, EventArgs e)
        {
            try
            {
                GrdRG23A1.Rows.Clear();
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void DTP3_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxttoDate.Text != "")
                {
                    if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFromDt.Text), Convert.ToDateTime(TxttoDate.Text), "From Date") == false)
                    {
                        TxttoDate.Text = "";
                        TxttoDate.Focus();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TbCtrlRG_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlRG.SelectedTab.Text == "Edit")
                {
                    GrdRG23A1.Rows.Clear();
                    SW.SWCntrlsClear(this);                   
                    StrAction = "Save";
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                   
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        GrdRG23A1.Rows.Clear();
                        SW.SWCntrlsClear(this);                       
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        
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

        private void FillGrid()
        {
            GrdRGA.Rows.Clear();
            DataTable dt = new DataTable();
            dt = BL.SelectRG23A( "","Fill");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i <dt.Rows.Count; i++)
                {
                    GrdRGA.Rows.Add();
                    GrdRGA.Rows[i].Cells[0].Value = dt.Rows[i]["RGNo"].ToString();
                    GrdRGA.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                }
            }
        }

        private void TxtSPurIndNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Purchase");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Purchase");
                FrmV.Show(this);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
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
                    StrAction = "Update";
                }
                if (txtRGNo.Text == "")
                {
                    MessageBox.Show("RG No should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    txtRGNo.Focus();
                }
                else
                {
                    if (SW.SWGridValidate(GrdRG23A1))
                    {
                        for (int i = 0; i < GrdRG23A1.RowCount - 1; i++)
                        {
                            Count = 0;
                            for (int j = 0; j < GrdRG23A1.ColumnCount; j++)
                            {
                                if (Convert.ToString(GrdRG23A1.Rows[i].Cells[j].Value) == "" || Convert.ToString(GrdRG23A1.Rows[i].Cells[j].Value) == "" || Convert.ToString(GrdRG23A1.Rows[i].Cells[j].Value) == "" || Convert.ToString(GrdRG23A1.Rows[i].Cells[j].Value) == "")
                                {
                                    Count++;
                                    if (GrdRG23A1.ColumnCount == Count)
                                    {
                                        MessageBox.Show("Empty Row should not allow", SW.strCompanyName);
                                        GrdRG23A1.Focus();
                                        GrdRG23A1.Rows[i].Cells[0].Selected = true;
                                        GrdRG23A1.CurrentCell = GrdRG23A1.Rows[i].Cells[0];
                                        return;
                                    }
                                }
                            }
                        }
                        if (SW.ValidateForm(this))
                        {
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);                             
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("Excise", "RG 23 A II");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    GrdRG23A1.Rows.Clear();
                    SW.SWCntrlsClear(this);                   
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    
                    txtRGNo.Focus();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSPurIndNo_DoubleClick_1(object sender, EventArgs e)
        {
            try
            {
                Callsearch("RG23A");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RG23A");
                FrmV.Show(this);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtSPurIndNo_Enter(object sender, EventArgs e)
        {
            try
            {
                labhelp.Visible = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtSPurIndNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int KeyDown = (int)Keys.F1;
                if ((int)e.KeyCode == KeyDown)
                {
                    Callsearch("RG23A");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RG23A");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtSPurIndNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                Callsearch("RG23A");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RG23A");
                FrmV.Show(this);
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtSPurIndNo_Leave(object sender, EventArgs e)
        {
            try
            {
                labhelp.Visible = false;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtSPurIndNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSRGNo.Text != "")
                {
                    GrdRGA.Rows.Clear();
                    DataTable dt = new DataTable();
                    dt = BL.SelectRG23A(FrmView.listvar, "SelectHd");
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i <dt.Rows.Count; i++)
                        {
                            GrdRGA.Rows.Add();
                            GrdRGA.Rows[i].Cells[0].Value = dt.Rows[i]["RGNo"].ToString();
                            GrdRGA.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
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

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSRGNo.Clear();
                FillGrid();
                TxtSRGNo.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdRGA_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdRGA.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdRGA.CurrentCell.ColumnIndex == 2)
                    {
                        SW.SetFunctionalrights("Excise", "RG 23 A II");
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        string Vou = Convert.ToString(GrdRGA.CurrentRow.Cells[0].Value);
                        string[] Vocher;
                        Vocher = Vou.Split("/".ToCharArray());
                        txtRGNo.Text = Vou.ToString().Substring(9,5);
                        txtAccyear.Text = Vocher[1];
                        DisplayHeaderTable(Convert.ToString(GrdRGA.CurrentRow.Cells[0].Value),"SelectHd");
                        DisplayDtTable(Convert.ToString(GrdRGA.CurrentRow.Cells[0].Value),"SelectDt");
                        TbCtrlRG.SelectedTab = Add;
                        //txtRGNo.Focus();
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdRGA.CurrentCell.ColumnIndex == 3)
                    {
                        SW.SetFunctionalrights("Excise", "RG 23 A II");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectRG23A(Convert.ToString(GrdRGA.CurrentRow.Cells[0].Value),"Delete");
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                TxtSRGNo.Clear();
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdRGA_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdRGA);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void FrmRG23APartII_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Excise", "RG 23 A II");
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

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RG23A");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RG23A");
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

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp2.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RG23A");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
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

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp2.Visible = false;
                CodeGen();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
           
            SaveFileDialog sfd = new SaveFileDialog();

            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdRG23A.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void GrdRG23A_Click(object sender, EventArgs e)
        {

        }
    }
}
       
       
   

