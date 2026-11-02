using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Data.SqlClient;
using System.Windows.Forms;

namespace SWOT_MFG
{
    public partial class FrmJobcardTransfer : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        DataTable dt = new DataTable();
        int IncNo;
        public FrmJobcardTransfer()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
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

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    

                    case "TransNo":
                        SW.SWComSearch("select distinct TransNo,TransDate,MainJobCardNo ,TransferJobcardNo  from Tbl_JobCardTransferHd", "TransNo", "TransNo", "TransDate", this, "", "Trans No", "Trans Date", "desc", "MainJobCardNo", "Main JobCardNo", "TransferJobcardNo", "Transfer JobcardNo", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Location":
                        SW.SWComSearch("select distinct LocationCode,LocationName  from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    //case "TransJobard":
                    //    SW.SWComSearch("select distinct A.jobcardNo,c.JobcardDate,A.FGItemCode,b.ItemName  from tbl_Itemissuestock A,viwitemalldetails b,ViwJobcard c  where a.FGItemCode=b.itemcode  and a.jobcardNo=c.SubAssJobCardNo and b.subgroup='" + txtSubgroup.Text + "' and a.jobcardNo<>'" + TxtMainJobcardNo.Text + "' and a.locationCode='" + txtLocationCode.Text + "'  and a.ItemCode in(select distinct b.MaterialCode from ViwMatReqIssInnerPnd b where b.PndQty>0 and b.JobCardno='" + TxtMainJobcardNo.Text + "')  and  a.IssueQty>0", "TransJobard", " A.jobcardNo", "c.JobcardDate", this, "where", "Transfer jobcard No", "Transfer Jobcard Date", "Asc", "A.FGItemCode", "Transfer Item Code", "b.ItemName", "Transfer Item Name", "", "", "", "", "", "", "", 0, "");
                    //    break;
                    case "TransJobard":
                        SW.SWComSearch("select distinct  A.JobCardno,b.JobCardDate,b.SubItemCode,c.itemname from ViwMatReqIssInnerPnd A,ViwJobcard b,viwitemalldetails c  where a.JobCardno=b.SubAssJobCardNo and b.SubItemCode=c.Itemcode   and c.subgroup='" + txtSubgroup.Text + "' and a.jobcardNo<>'" + TxtMainJobcardNo.Text + "'   and a.MaterialCode in(select ItemCode  from Tbl_ItemIssuestock  where  IssueQty>0 and JobCardno='" + TxtMainJobcardNo.Text + "')", "TransJobard", " A.jobcardNo", "c.JobcardDate", this, "where", "Transfer jobcard No", "Transfer Jobcard Date", "Asc", "b.SubItemCode", "Transfer Item Code", "b.ItemName", "Transfer Item Name", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "MainJobcard":
                        SW.SWComSearch("select distinct A.jobcardNo,c.JobcardDate,A.FGItemCode,b.ItemName from tbl_Itemissuestock A,viwitemalldetails b,ViwJobcard c  where a.FGItemCode=b.itemcode  and  a.IssueQty>0 and a.jobcardNo=c.SubAssJobCardNo  and a.locationCode='" +txtLocationCode.Text+"'", "MainJobcard", "A.jobcardNo", "c.JobcardDate", this, "where", "Mainjobcard No", "Mainjobcard Date","Asc" ,"A.FGItemCode", "MainItem Code", "b.ItemName", "MainItem Name", "", "", "", "", "", "", "", 0, "");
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
                    case "Location":
                        txtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        break;
                    case "TransNo":
                        TxtSToolCode.Text = FrmView.listvar;
                        break;
                    case "TransJobard":
                        TxttransferJobcardNo.Text = FrmView.listvar;
                        TxttransjobcardDate.Text = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                        TxttransferItemCode.Text = FrmView.ListSubVar1;
                        TxttransferItemName.Text = FrmView.ListSubVar2;
                        FillProduct();

                        break;
                    case "MainJobcard":
                        TxtMainJobcardNo.Text = FrmView.listvar;
                        TxtMainJobcardDate.Text = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                        TxtMainItemCode.Text = FrmView.ListSubVar1;
                        TxtMainItemName.Text = FrmView.ListSubVar2;
                        txtSubgroup.Text = SW.SWGet_Name("SubGroup", "viwitemalldetails", "ItemCode", FrmView.ListSubVar1);
                        break;

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
      

        public void DisplayProduct(string FlagType,string transNo)
        {
            try
            {
                DataTable dt = new DataTable();
                dt = BL.SelectJobcardTransfer(FlagType, transNo,"","");
                GrdProduct.Rows.Clear();
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i <= dt.Rows.Count - 1; i++)
                    {
                        GrdProduct.Rows.Add();
                        GrdProduct.Rows[i].Cells["ItemCode"].Value = dt.Rows[i]["ItemCode"].ToString();
                        GrdProduct.Rows[i].Cells["ItemName"].Value = SW.SWGet_Name("Itemname", "viwitemalldetails", "itemcode", dt.Rows[i]["ItemCode"].ToString());
                        GrdProduct.Rows[i].Cells["MainJobcardQty"].Value = dt.Rows[i]["MainJobQty"].ToString();
                        GrdProduct.Rows[i].Cells["TransferQty"].Value = dt.Rows[i]["TransferJobQty"].ToString();
                        GrdProduct.Rows[i].Cells["Uom"].Value = dt.Rows[i]["Uom"].ToString();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FillProduct()
        {
            DataTable DtFill = new DataTable();
            GrdProduct.Rows.Clear();
            DtFill = BL.SelectJobcardTransfer("FillItem", "",TxtMainJobcardNo.Text,TxttransferJobcardNo.Text);
            if (DtFill.Rows.Count > 0)
            {
                for (int i = 0; i <= DtFill.Rows.Count - 1; i++)
                {
                    GrdProduct.Rows.Add();
                    GrdProduct.Rows[i].Cells["ItemCode"].Value = DtFill.Rows[i]["ItemCode"].ToString();
                    GrdProduct.Rows[i].Cells["ItemName"].Value = SW.SWGet_Name("ItemName", "viwitemalldetails", "ItemCode", Convert.ToString(GrdProduct.Rows[i].Cells["ItemCode"].Value));
                    GrdProduct.Rows[i].Cells["MainJobcardQty"].Value = DtFill.Rows[i]["MainJobcardQty"].ToString();
                    GrdProduct.Rows[i].Cells["Uom"].Value = SW.SWGet_Name("Uom", "Tbl_itemhd", "ItemCode", Convert.ToString(GrdProduct.Rows[i].Cells["ItemCode"].Value));
                    DataTable DtPndFill = new DataTable();
                    DtPndFill = BL.SelectJobcardTransfer("FillPndQty", "", TxttransferJobcardNo.Text, Convert.ToString(GrdProduct.Rows[i].Cells["ItemCode"].Value));
                    if (DtPndFill.Rows.Count > 0)
                    {
                        GrdProduct.Rows[i].Cells["PndingQty"].Value = DtPndFill.Rows[0]["PndQty"].ToString();
                    }
                    else
                    {
                        GrdProduct.Rows[i].Cells["PndingQty"].Value = 0.00;
                    }


                }
            }
        }

        public void DisplayHeaderTable(string FlagType,string transNo)
        {
            try
            {
                DataTable dt = new DataTable();
                dt= BL.SelectJobcardTransfer("SelectHd", transNo,"","");
                if (dt.Rows.Count > 0)
                {
                    txtLocationCode.Text = dt.Rows[0]["LocationCode"].ToString();
                    TxtLocationName.Text=SW.SWGet_Name("LocationName","Tbl_Location","LocationCode",txtLocationCode.Text);
                    TxttransferJobcardNo.Text = dt.Rows[0]["TransferJobcardNo"].ToString();
                    TxttransjobcardDate.Text =Convert.ToDateTime(SW.SWGet_Name("JobcardDate", "ViwJobcard", "SubAssJobCardNo", TxttransferJobcardNo.Text)).ToString("dd/MM/yyyy");
                    TxtMainJobcardNo.Text = dt.Rows[0]["MainJobCardNo"].ToString();
                    TxtMainJobcardDate.Text = Convert.ToDateTime(SW.SWGet_Name("JobcardDate", "ViwJobcard", "SubAssJobCardNo", TxtMainJobcardNo.Text)).ToString("dd/MM/yyyy");
                    TxtAccyear.Text = dt.Rows[0]["AccYear"].ToString();
                    TxtincNo.Text = dt.Rows[0]["IncNo"].ToString();
                    TxtMainItemCode.Text = dt.Rows[0]["MainItemcode"].ToString();
                    TxtMainItemName.Text = dt.Rows[0]["itemname"].ToString();
                    TxttransferItemCode.Text = dt.Rows[0]["TransferItemcode"].ToString();
                    TxttransferItemName.Text = dt.Rows[0]["TransferItem"].ToString();
                    TxtReason.Text = dt.Rows[0]["Reason"].ToString();
                }
            }
             catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

      

        public void ChangeRecord(String StrAction)
        {
            try
            {
                String Flagtype = "";
                if (StrAction == "Save")
                {
                    Flagtype = "Insert";
                    InsertTable(Flagtype);
                }
                else if (StrAction == "Update")
                {
                    Flagtype = "Update";
                    InsertTable(Flagtype);
                }
                else if (StrAction == "Delete")
                {
                    Flagtype = "Delete";
                    InsertTable(Flagtype);
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void InsertTable(string Flagtype)
        {
            DataTable DtData = new DataTable();
            DataTable DtData1 = new DataTable();
            DataRow DRow1=null;
            DataTable DtAllocate = new DataTable();
            Blayer BL = new Blayer();
            if (BtnSubmit.Text == "&Submit")
            {
                CodeGen();
            }
            string com = txtLocationCode.Text + TxttransNo.Text + "/" + TxtAccyear.Text;
            DtData1.Columns.Add(new DataColumn("TransNo",typeof(String)));
            DtData1.Columns.Add(new DataColumn("ItemCode",typeof(String)));
            DtData1.Columns.Add(new DataColumn("MainJobQty", typeof(String)));
            DtData1.Columns.Add(new DataColumn("TransferJobQty", typeof(String)));
            DtData1.Columns.Add(new DataColumn("UOM", typeof(String)));
            DtData1.Columns.Add(new DataColumn("SINO", typeof(int)));
            DtData1.Rows.Clear();
            for(int j=0;j<GrdProduct.Rows.Count-1;j++)
            {
                if (Convert.ToDouble(GrdProduct.Rows[j].Cells["TransferQty"].Value)>0)
                {
                    DRow1 = DtData1.NewRow();
                    DRow1["TransNo"] = TxttransNo.Text;
                    DRow1["ItemCode"] = Convert.ToString(GrdProduct.Rows[j].Cells["ItemCode"].Value);
                    DRow1["MainJobQty"] = Convert.ToString(GrdProduct.Rows[j].Cells["MainJobcardQty"].Value);
                    DRow1["TransferJobQty"] = Convert.ToString(GrdProduct.Rows[j].Cells["TransferQty"].Value);
                    DRow1["UOM"] = Convert.ToString(GrdProduct.Rows[j].Cells["UOM"].Value);
                    DRow1["SINO"] = j + 1;
                    DtData1.Rows.Add(DRow1);
                }
            }

            dt = BL.InsertJobcardTransfer(com, TxtTransDate.Text, TxtMainJobcardNo.Text, TxttransferJobcardNo.Text, Flagtype, SWOT_MFG.MdlAuto.StrUserName, DtData1, TxtAccyear.Text, TxtincNo.Text, txtLocationCode.Text, TxtMainItemCode.Text, TxttransferItemCode.Text, TxtReason.Text);
           

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
              //  SW.SetFunctionalrights("Production", "Mould Details");
                SW.SWFormButtonStatus(this, StrAction);
                StrAction = "Save";
                BtnSubmit.Text = "&Submit";
                txtLocationCode.ReadOnly = false;
                SW.SWCntrlsClear(this);
                GrdProduct.Rows.Clear();
                FillGrid();
                txtLocationCode.Focus();
                TxtTransDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                TxtAccyear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                BtnSubmit.Enabled = true;
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        private void FrmTool_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWGridColor(GrdOperation);
                SW.SWRowHeaderNo(GrdOperation);
                SW.SWGridColor(GrdProduct);
                SW.SWRowHeaderNo(GrdProduct);
               // SW.SetFunctionalrights("Production", "Mould Details");
                SW.SWDatePicker(this);
                SW.SWFormButtonStatus(this, "");
               // FillGrid();
                txtLocationCode.Focus();
                TxtTransDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                TxtAccyear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                SW.SWFormColor(this);
               
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void FrmTool_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmTool_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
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
                SW.SetFunctionalrights("Production", "Mould Details");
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

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    //if (SW.ChkRepeatData("Tbl_MouldHt", "MouldNo", txtLocationCode.Text))
                    //{
                        StrAction = "Save";
                   // }
                }
                else
                {
                    StrAction = "Update";
                }
                if (SW.ValidateForm(this))
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        if (ChkStockQty() == false)
                        {
                            return;
                        }
                    }
                    if (ChkReceivedQty() == false)
                    {
                        return;
                    }
                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        ChangeRecord(StrAction);                       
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
            GrdOperation.Rows.Clear();
            DataTable dt = new DataTable();
            dt = BL.SelectJobcardTransfer("Fill", "","","");
            int row = dt.Rows.Count;
            GrdOperation.Rows.Clear();
            for (int i = 0; i < row; i++)
            {
                GrdOperation.Rows.Add();
                GrdOperation.Rows[i].Cells[0].Value = dt.Rows[i]["TransNo"].ToString();
                GrdOperation.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["TransDate"]).ToString("dd/MM/yyyy");
                GrdOperation.Rows[i].Cells[2].Value = dt.Rows[i]["MainJobCardNo"].ToString();
                GrdOperation.Rows[i].Cells[3].Value = dt.Rows[i]["TransferJobcardNo"].ToString();
                GrdOperation.Rows[i].Cells[4].Value = dt.Rows[i]["LocationCode"].ToString();
            }           
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                //SW.SetFunctionalrights("Production", "Mould Details");
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    
                    GrdProduct.Rows.Clear();
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    FillGrid();
                    txtLocationCode.ReadOnly = false;
                    txtLocationCode.Focus();
                    TxtTransDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    TxtAccyear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                    BtnSubmit.Enabled = true;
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
                TxtSToolCode.Clear();
                FillGrid();
                TxtSToolCode.Focus();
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
            if (BtnSubmit.Text == "&Submit")
            {

                IncNo = SW.SWGetMaxCode("Tbl_JobCardTransferHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, txtLocationCode.Text);
                TxttransNo.Text =  Convert.ToString(string.Format("{0:D5}", IncNo));
                TxtincNo.Text = Convert.ToString(string.Format("{0:D5}", IncNo));
                TxtTransDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                TxtAccyear.Text = Convert.ToString(SW.STGenAccYear().ToString());

            }
        }

        private void GrdOperation_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value) != "" || Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value) != null)
                {
                    if (GrdOperation.CurrentCell.ColumnIndex == 5)
                    {
                       // SW.SetFunctionalrights("Production", "Mould Details");
                        //FrmTool_Activated("", e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        string sp = (Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value));
                        string[] sps;
                       sps = sp.Split("/".ToCharArray());
                       txtLocationCode.Text = Convert.ToString(GrdOperation.CurrentRow.Cells[4].Value);
                       TxttransNo.Text = sps[0].ToString().Substring(Convert.ToUInt16(txtLocationCode.Text.ToString().Length));
                       TxtAccyear.Text = sps[1];
                       TxtTransDate.Text = Convert.ToDateTime(GrdOperation.CurrentRow.Cells[1].Value).ToString("dd/MM/yyyy");
                       DisplayHeaderTable("SelectHd", Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value));
                       DisplayProduct("SelectDt", Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value));
                       TbTool.SelectedTab = Add;
                       txtLocationCode.ReadOnly = true;
                     
                       SW.SWFormButtonStatus(this, "Update");
                       BtnSubmit.Enabled = false;
                      
                    }
                    else if (GrdOperation.CurrentCell.ColumnIndex == 6)
                    {
                       // SW.SetFunctionalrights("Production", "Mould Details");
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            StrAction = "Delete";
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectJobcardTransfer("Delete",Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value),"","");
                           // DeleteDtData = BL.SelectToolNew(Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value), "Delete Machine");
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                TxtSToolCode.Clear();
                                FillGrid();
                                BtnSubmit.Enabled = true;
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

        private void GrdOperation_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdOperation);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdOperation_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdOperation);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
     
        private void TbTool_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbTool.SelectedTab.Text == "Edit")
                {
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    FillGrid();
                  //  SW.SetFunctionalrights("Production", "Mould Details");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    GrdProduct.Rows.Clear();
                    //TxtTransDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                   // TxtAccyear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        TxtTransDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        TxtAccyear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                        GrdProduct.Rows.Clear();
                        BtnSubmit.Enabled = true;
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

        private void TxtSToolCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Mould");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Mould");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSToolCode_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSToolCode, lblEdit, 0);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSToolCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Mould");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Mould");
                        FrmV.Show(this);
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

        private void TxtSToolCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Mould");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Mould");
                    FrmV.Show(this);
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

        private void TxtSToolCode_Leave(object sender, EventArgs e)
        {
            try
            {
                lblEdit.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSToolCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSToolCode.Text != "")
                {
                    GrdOperation.Rows.Clear();
                    DataTable dt = new DataTable();
                    dt = BL.SelectJobcardTransfer("TextChange", TxtSToolCode.Text,"","");
                    int row = dt.Rows.Count;                  
                    for (int i = 0; i < row; i++)
                    {
                        GrdOperation.Rows.Add();
                        GrdOperation.Rows[i].Cells[0].Value = dt.Rows[i]["TransNo"].ToString();
                        GrdOperation.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["TransDate"]).ToString("dd/MM/yyyy");
                        GrdOperation.Rows[i].Cells[2].Value = dt.Rows[i]["MainJobCardNo"].ToString();
                        GrdOperation.Rows[i].Cells[3].Value = dt.Rows[i]["TransferJobcardNo"].ToString();
                        GrdOperation.Rows[i].Cells[4].Value = dt.Rows[i]["LocationCode"].ToString();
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

      
      

      

      
        private void FrmTool_Activated(object sender, EventArgs e)
        {
            try
            {
                //String Temp = "";
                //Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAdmin", "Parent", "Customer Work Order", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                //if (Temp == "")
                //{
                //    MdlAuto.StrUpate = "1";
                //}
                //else
                //{
                //    MdlAuto.StrUpate = "1";
                //}
                //String Temp1 = "";
                //Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAdmin", "Parent", "Customer Work Order", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                //if (Temp1 == "")
                //{
                //    MdlAuto.StrDelete = "0";
                //}
                //else
                //{
                //    MdlAuto.StrDelete = "1";
                //}

                MdlAuto.StrUpate = "1";
                MdlAuto.StrDelete = "1";
                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdProduct_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdProduct, 0, 13);
                }
                
                 if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdProduct);
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdProduct.Rows.Insert(GrdProduct.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdProduct);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdProduct_KeyPress(object sender, KeyPressEventArgs e)
        {
          
        }

        private void GrdProduct_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            //try
            //{
            //    if (GrdProduct.CurrentCell.ColumnIndex == 4)
            //    {
            //        if (Convert.ToDouble(GrdProduct.CurrentRow.Cells["TransferQty"].Value) > Convert.ToDouble(GrdProduct.CurrentRow.Cells["MainJobcardQty"].Value))
            //        {
            //            MessageBox.Show("Transfered Qty should Not greater than Main Jobcard Qty", SW.strCompanyName);
            //            GrdProduct.CurrentRow.Cells["TransferQty"].Value = "0.00";
            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void GrdProduct_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            //try
            //{
            //    if (GrdProduct.CurrentCell.ColumnIndex == 3)
            //    {
            //        if (Convert.ToDouble(GrdProduct.CurrentRow.Cells["TransferQty"].Value) > Convert.ToDouble(GrdProduct.CurrentRow.Cells["MainJobcardQty"].Value))
            //        {
            //            MessageBox.Show("Transfered Qty should Not greater than Main Jobcard Qty",SW.strCompanyName);
            //            GrdProduct.CurrentRow.Cells["TransferQty"].Value = "0.00";
            //        }
            //    }
            
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }


        
        private void GrdProduct_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdProduct);
        }

        private void GrdProduct_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdProduct);
        }

        private void GrdCavity_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
           
        }

        private void GrdCavity_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
          
        }

        private void TxtServiceFrequency_KeyPress(object sender, KeyPressEventArgs e)
        {
           
        }

        private void TxtNoofShots_KeyPress(object sender, KeyPressEventArgs e)
        {
            
        }

        private void CmbMouldOwnedBy_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbMouldType_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void textBox1_TextChanged(object sender, EventArgs e)
        {

        }

        private void FrmTool_FormClosing(object sender, KeyEventArgs e)
        {

        }

        private void txtLocationCode_TextChanged(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                CodeGen();
            }
        }

        private void txtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                try
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobcardTransfer");
                    FrmV.Show(this);
                }
                catch (Exception ex)
                {
                    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                    System.Diagnostics.StackFrame sf = st.GetFrame(0);
                    MessageBox.Show(ex.Message.ToString());
                }
            }
        }

        private void txtLocationCode_Enter(object sender, EventArgs e)
        {
            LblLoc.Visible = true;
        }

        private void txtLocationCode_Leave(object sender, EventArgs e)
        {
            LblLoc.Visible = false;
        }

        private void txtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyCode != Keys.Escape)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Location");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobcardTransfer");
                            FrmV.Show(this);
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
                    }
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {

                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {

                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobcardTransfer");
                        FrmV.Show(this);
                    }
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSToolCode_DoubleClick_1(object sender, EventArgs e)
        {
            try
            {
                Callsearch("TransNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobcardTransfer");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSToolCode_Enter_1(object sender, EventArgs e)
        {
            lblEdit.Visible = true;
        }

        private void TxtSToolCode_KeyDown_1(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("TransNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobcardTransfer");
                        FrmV.Show(this);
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

        private void TxtSToolCode_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("TransNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobcardTransfer");
                    FrmV.Show(this);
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

        private void TxtSToolCode_Leave_1(object sender, EventArgs e)
        {
            lblEdit.Visible = false;
        }

        private void TxtMainJobcardNo_DoubleClick(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                try
                {
                    Callsearch("MainJobcard");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobcardTransfer");
                    FrmV.Show(this);
                }
                catch (Exception ex)
                {
                    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                    System.Diagnostics.StackFrame sf = st.GetFrame(0);
                    MessageBox.Show(ex.Message.ToString());
                }
            }
        }

        private void TxtMainJobcardNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyCode != Keys.Escape)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("MainJobcard");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobcardTransfer");
                            FrmV.Show(this);
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
                    }
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMainJobcardNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {

                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {

                        Callsearch("MainJobcard");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobcardTransfer");
                        FrmV.Show(this);
                    }
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMainJobcardNo_Leave(object sender, EventArgs e)
        {
            label12.Visible = false;
        }

        private void TxtMainJobcardNo_Enter(object sender, EventArgs e)
        {
            label12.Visible = true;
        }

        private void TxttransferJobcardNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyCode != Keys.Escape)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            if (TxtMainJobcardNo.Text != "")
                            {
                                Callsearch("TransJobard");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobcardTransfer");
                                FrmV.Show(this);
                            }
                            else
                            {
                                MessageBox.Show("Please select the MainJobcard", SW.strCompanyName);
                                return;
                            }
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
                    }
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxttransferJobcardNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                  
                        if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                        {

                            if (TxtMainJobcardNo.Text != "")
                            {
                                Callsearch("TransJobard");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobcardTransfer");
                                FrmV.Show(this);
                            }
                            else
                            {
                                MessageBox.Show("Please select the MainJobcard", SW.strCompanyName);
                                return;
                            }

                        }
                        e.Handled = true;
                   
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxttransferJobcardNo_Leave(object sender, EventArgs e)
        {
            label13.Visible = false;
        }

        private void TxttransferJobcardNo_Enter(object sender, EventArgs e)
        {
            label13.Visible = true;
        }

        private void TxttransferJobcardNo_DoubleClick(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                try
                {
                    if (TxtMainJobcardNo.Text != "")
                    {
                        Callsearch("TransJobard");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobcardTransfer");
                        FrmV.Show(this);
                    }
                    else
                    {
                        MessageBox.Show("Please select the MainJobcard",SW.strCompanyName);
                        return;
                    }
                }
                catch (Exception ex)
                {
                    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                    System.Diagnostics.StackFrame sf = st.GetFrame(0);
                    MessageBox.Show(ex.Message.ToString());
                }
            }
        }

        private void TxtSToolCode_TextChanged_1(object sender, EventArgs e)
        {

        }

        private void GrdOperation_RowsAdded_1(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdOperation);
        }

        private void GrdOperation_RowsRemoved_1(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdOperation);
        }

        private void GrdProduct_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdProduct.CurrentCell.ColumnIndex == 3)
                {
                    if (Convert.ToDouble(GrdProduct.CurrentRow.Cells["TransferQty"].Value) > Convert.ToDouble(GrdProduct.CurrentRow.Cells["PndingQty"].Value))
                    {
                        MessageBox.Show("Transferred Jobcard Item PndQty is, " + " " + " " + GrdProduct.CurrentRow.Cells["PndingQty"].Value + "", SW.strCompanyName);
                        GrdProduct.CurrentRow.Cells["TransferQty"].Value = 0.00;
                        return;
                    }
                    if (Convert.ToDouble(GrdProduct.CurrentRow.Cells["TransferQty"].Value) > Convert.ToDouble(GrdProduct.CurrentRow.Cells["MainJobcardQty"].Value))
                    {
                        MessageBox.Show("Transferred Qty should Not greater than Main Jobcard Qty", SW.strCompanyName);
                        GrdProduct.CurrentRow.Cells["TransferQty"].Value = 0.00;
                        return;
                    }
                    


                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private bool ChkReceivedQty()
        {

            bool ChkQty = true;
            DataTable DTMain = new DataTable();
            DataRow DRow1;

            DTMain.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DTMain.Columns.Add(new DataColumn("TransferQty", typeof(double)));


            for (int i = 0; i < GrdProduct.RowCount - 1; i++)
            {
                if (Convert.ToDouble(GrdProduct.Rows[i].Cells["TransferQty"].Value) > 0)
                {
                    DRow1 = DTMain.NewRow();
                    DRow1["ItemCode"] = Convert.ToString(GrdProduct.Rows[i].Cells["ItemCode"].Value);
                    DRow1["TransferQty"] = Convert.ToDouble(GrdProduct.Rows[i].Cells["TransferQty"].Value);
                    DTMain.Rows.Add(DRow1);
                }
            }


            if (DTMain.Rows.Count == 0)
            {
                MessageBox.Show("Should Be Must any one Jobcard Transfer", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                ChkQty = false;
            }
            DTMain.Rows.Clear();

            return ChkQty;
        }

        private bool ChkStockQty()
        {
            bool retchkqty = true;
            double IssueQty, ReturnQty, StockQty, OldQty;
            string JobCatrdNo, FGCode, ItemCode;
            for (int i = 0; i < GrdProduct.Rows.Count; i++)
            {

                if (Convert.ToDouble(GrdProduct.Rows[i].Cells["TransferQty"].Value) > 0)
                {
                    StockQty = 0; ReturnQty = 0; OldQty = 0;

                    JobCatrdNo = TxtMainJobcardNo.Text;
                    FGCode = TxtMainItemCode.Text;
                    ItemCode = Convert.ToString(GrdProduct.Rows[i].Cells["ItemCode"].Value);
                    IssueQty = Convert.ToDouble(GrdProduct.Rows[i].Cells["MainJobcardQty"].Value);
                    ReturnQty = Convert.ToDouble(GrdProduct.Rows[i].Cells["TransferQty"].Value);

                    DataTable DT = new DataTable();
                    DT = BL.SelectJobcardTransfer("CheckStock", ItemCode, TxtMainJobcardNo.Text, TxtMainItemCode.Text);
                    if (DT.Rows.Count > 0)
                    {
                        if (DT.Rows[0]["IssueQty"] != DBNull.Value)
                        {
                            StockQty = Convert.ToDouble(DT.Rows[0]["IssueQty"]);
                        }
                    }



                    if (ReturnQty > StockQty + OldQty)
                    {

                        MessageBox.Show("This Item Code " + GrdProduct.Rows[i].Cells["Itemcode"].Value + " Pnd Qty " + GrdProduct.Rows[i].Cells["TransferQty"].Value+ " is Mismatched,Please Refresh The Process", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                        GrdProduct.Rows[i].Cells["TransferQty"].Value = 0.00;
                        retchkqty = false;
                        break;
                    }
                }
            }
                return retchkqty;
            

        }

        private void GrdOperation_Sorted(object sender, EventArgs e)
        {
            SW.SWRowHeaderNo(GrdOperation);
        }

         
    }
}
              
 
    

