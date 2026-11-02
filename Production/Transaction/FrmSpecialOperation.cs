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
    public partial class FrmSpecialOperation : Form
    {
        SWOTCommon SW = new SWOTCommon();
        SWOTCommonNew Sw = new SWOTCommonNew();
        Blayer BL = new Blayer();
        int IncNo;
        String StrAction, ErrorResult;

        public FrmSpecialOperation()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void FrmSpecialOperation_Load(object sender, EventArgs e)
        {
            SW.SWFormColor(this);
            SW.SWLabelColor(this);
            CodeGenNew();
            CmbType.SelectedIndex = 0;
           // SW.SWLabelForeColor(this);
            
        }

        public void Callsearch(String _strOpt)
        {
            try
            {
                switch (_strOpt)
                {

                    case "TransNo":
                        //SW.SWComSearch("select IssueNo,IssueDate,RequestNo from Tbl_MatIssHd where issueType='Shearing Request' and AccYear='" + MdlAuto.StrAccYear + "' and LocationCode='" + TxtLocationCode.Text + "'and IssueNo not in(select IssueNo from ShearingProdEntryHd where AccYear='" + MdlAuto.StrAccYear + "' and LocationCode='" + TxtLocationCode.Text + "')", "Requisition", "IssueNo", "IssueDate", this, "where", "Issue No", "Issue Date", "Desc", "RequestNo", "Request No", "", "", "", "", "", "", "", "", "", 0, "");
                        SW.SWComSearch("select TransactionNo from Tbl_ODMachine", "TransNo", "TransactionNo", "", this, "", "Transaction No", "", "Desc", "", "  ", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "JOBCARD":
                        SW.SWComSearch("select Distinct JobCardNo from ViwODMaching where Type='Production'", "JOBCARD", "JobCardNo", "", this, "where", "JobCard No", "", "Desc", "", "  ", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Item":
                        if (CmbType.Text == "Production")
                        {
                            SW.SWComSearch("select ItemCode,ItemName,Quantity,BinNO from ViwODMaching where Type='Production' and JobCardNo='" + txtjobCard.Text + "' ", "Item", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "Quantity", "Quantity", "BinNo", "Bin No", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("select ItemCode,ItemName,Quantity from ViwODMaching where Type='RM' and JobCardNo='" + txtjobCard.Text + "' ", "Item", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "Quantity", "Quantity", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;

                    case "RMCOVERSION":
                        SW.SWComSearch("select  Distinct JobCardNo from ViwODMaching where Type='RM'", "JOBCARD", "JobCardNo", "", this, "where", "JobCard No", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "OpCode":
                        SW.SWComSearch("select OperationCode,OperationName from Tbl_Operation where SpecialProcess ='1'", "OpCode", "OperationCode", "OperationName", this, "where", "Operation Code", "Operation Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Machine":
                        SW.SWComSearch("select MachineCode,MachineName from Tbl_MachineHd", "Machine", "MachineCode", "MachineName", this, "", "Machine Code", "Machine Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Location":
                        SW.SWComSearch("select LocationCode,LocationName from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "OpCode":
                  txtoperationcode.Text= FrmView.listvar;
                   txtoperationname.Text = FrmView.ListSubVar;
                    break;

                case "JOBCARD":
                    txtjobCard.Text = FrmView.listvar;
                    //TxtSLocName.Text = FrmView.ListSubVar;
                    break;

                case "TransNo":
                    txtStransno.Text= FrmView.listvar;
                    break;

                case "SIssueNo":
                    //TxtSIssueNo.Text = FrmView.listvar;
                    break;

                case "Item":
                    if (CmbType.Text == "Production")
                    {
                        txtitemcode.Text = FrmView.listvar;
                        txtitemname.Text = FrmView.ListSubVar;
                        txtprocessqty.Text = FrmView.ListSubVar1;
                        txtbin.Text = FrmView.ListSubVar2;
                    }
                    else
                    {
                        txtitemcode.Text = FrmView.listvar;
                        txtitemname.Text = FrmView.ListSubVar;
                        txtprocessqty.Text = FrmView.ListSubVar1;
                    }
                    break;

                case "Machine":
                    txtmachinecode.Text = FrmView.listvar;
              txtmachinename.Text = FrmView.ListSubVar;
                    break;

                case "RMCOVERSION":
                    txtjobCard.Text = FrmView.listvar;
                    break;

                case "Location":
                    txtlocationcode.Text = FrmView.listvar;
                    txtlocationname.Text = FrmView.ListSubVar;
                    //TxtReqNo.Text = FrmView.ListSubVar1;
                    //DisplayInitialIssue();
                    break;


            }
        }

        

        private void txtprdentryno_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("RMCOVERSION");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SpecialOperation");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtprdentryno_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {

                int keyCode = (int)Keys.F1;
                if (((int)e.KeyCode == keyCode) && e.KeyCode != Keys.Escape)
                {
                    Callsearch("RMCOVERSION");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SpecialOperation");
                    FrmV.Show(this);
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtprdentryno_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("RMCOVERSION");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SpecialOperation");
                    FrmV.Show(this);
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void tabPage1_Click(object sender, EventArgs e)
        {

        }

        private void textBox7_TextChanged(object sender, EventArgs e)
        {

        }

        private void txtoperationcode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("OpCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SpecialOperation");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtoperationcode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {

                int keyCode = (int)Keys.F1;
                if (((int)e.KeyCode == keyCode) && e.KeyCode != Keys.Escape)
                {
                    Callsearch("OpCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SpecialOperation");
                    FrmV.Show(this);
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtoperationcode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("OpCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SpecialOperation");
                    FrmV.Show(this);
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtitemcode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Item");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SpecialOperation");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtitemcode_KeyDown(object sender, KeyEventArgs e)
        {

            try
            {

                int keyCode = (int)Keys.F1;
                if (((int)e.KeyCode == keyCode) && e.KeyCode != Keys.Escape)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SpecialOperation");
                    FrmV.Show(this);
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtitemcode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SpecialOperation");
                    FrmV.Show(this);
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbType.Text == "Production")
            {
                lbltype.Text = "JobCard No:";
                lblbin.Visible = true;
                txtbin.Visible = true;
                
            }
            else if (CmbType.Text == "RM")
            {
                lbltype.Text = "PRD No:";
                lblbin.Visible = false;
                txtbin.Visible = false;
               
            }
            txtjobCard.Text = "";
            txtitemcode.Text = "";
            txtitemname.Text = "";
            txtprocessqty.Text = "";
            txtacqty.Text = "";
            txtoperationcode.Text = "";
            txtoperationname.Text = "";
                txtproduceqty.Text="";
        }

        private void txtmachinecode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Machine");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SpecialOperation");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtmachinecode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {

                int keyCode = (int)Keys.F1;
                if (((int)e.KeyCode == keyCode) && e.KeyCode != Keys.Escape)
                {
                    Callsearch("Machine");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SpecialOperation");
                    FrmV.Show(this);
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtmachinecode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Machine");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SpecialOperation");
                    FrmV.Show(this);
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtjobCard_DoubleClick(object sender, EventArgs e)
        {

            try
            {
                if (CmbType.Text == "Production")
                {
                    Callsearch("JOBCARD");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SpecialOperation");
                    FrmV.Show(this);
                }
                else
                {
                    Callsearch("RMCOVERSION");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SpecialOperation");
                    FrmV.Show(this);
                }
                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtjobCard_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {

                int keyCode = (int)Keys.F1;
                if (((int)e.KeyCode == keyCode) && e.KeyCode != Keys.Escape)
                {
                    if (CmbType.Text == "Production")
                    {
                        Callsearch("JOBCARD");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SpecialOperation");
                        FrmV.Show(this);
                    }
                    else
                    {
                        Callsearch("RMCOVERSION");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SpecialOperation");
                        FrmV.Show(this);
                    }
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtjobCard_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (CmbType.Text == "Production")
                    {
                        Callsearch("JOBCARD");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SpecialOperation");
                        FrmV.Show(this);
                    }
                    else
                    {
                        Callsearch("RMCOVERSION");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SpecialOperation");
                        FrmV.Show(this);
                    }
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CodeGenNew()
        {
            try
            {
                if (btnsubmit.Text == "&Submit")
                {

                    IncNo = SW.SWGetMaxCode("Tbl_ODMachine", "IncNo", "", "", "","");
                    txttransno.Text =  Convert.ToString(string.Format("{0:D5}", IncNo));
                        TxtAccYear.Text = MdlAuto.StrAccYear;
                        txttransdate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        //if (SW.SWValidateDate(Convert.ToDateTime(TxtEntryDt.Text).ToString("MM/dd/yyyy")) == false)
                        //{
                        //    TxtEntryDt.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                        //}
                    
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }
        private void btnsubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (btnsubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                }
                else
                {
                    StrAction = "Update";
                }
                if (string.IsNullOrEmpty(txtacqty.Text))
                {
                    MessageBox.Show("Accepted Quantity Should Not be Empty");
                }
                 if (SW.ValidateForm(this))
                    {

                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                        }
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



        private void InsertTable(string FlagType)
        {
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
           // string com = txtMacCode.Text;
           // DataRow DRow = null;

           // DtData.Columns.Add(new DataColumn("MachineCode", typeof(string)));
           // DtData.Columns.Add(new DataColumn("OperationCode", typeof(string)));
           // DtData.Columns.Add(new DataColumn("SINO", typeof(int)));

           //// for (int i = 0; i < GridOP.RowCount - 1; i++)
           // {

           //     DRow = DtData.NewRow();
           //   //  DRow["MachineCode"] = Convert.ToString(com);
           //   //  DRow["OperationCode"] = Convert.ToString(GridOP.Rows[i].Cells[0].Value);
           //     DRow["SINO"] = Convert.ToInt32(i + 1);
           //     DtData.Rows.Add(DRow);
           //     DtAllocate = DtData;

           // }
           // DtAllocate1 = DtData1;


            DtInsert = BL.ODMachineselect((txtlocationcode.Text+txttransno.Text+TxtAccYear.Text), txttransdate.Text, CmbType.Text, txtmachinecode.Text, txtjobCard.Text, txtitemcode.Text, txtoperationcode.Text, txtprocessqty.Text
     , txtproduceqty.Text, txtacqty.Text, IncNo, FlagType,txtbin.Text,txtlocationcode.Text);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                //DtData.Rows.Clear();
                //DtData1.Rows.Clear();
                //GridOP.Rows.Clear();
                //GridMachine.Rows.Clear();
                SW.SWCntrlsClear(this);
                //SW.SetFunctionalrights("Production", "Machine Details");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                CodeGenNew();
                //FillGrid();
                //txtcatcode.Focus();
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void txtprocessqty_TextChanged(object sender, EventArgs e)
        {
            txtproduceqty.Text = txtprocessqty.Text;
        }

        
        public void FillGrid()
        {
            DataTable dt = new DataTable();
            GrdODMachine.Rows.Clear();
            dt = BL.ODMachine("", "", "", "", "", "", "", "", "", "", IncNo, "Fill");
            if(dt.Rows.Count>0)
            {
                for(int i=0;i<dt.Rows.Count;i++)
                {
                    GrdODMachine.Rows.Add();
                    GrdODMachine.Rows[i].Cells[0].Value = dt.Rows[i]["TransactionNo"].ToString();
                    GrdODMachine.Rows[i].Cells[1].Value = dt.Rows[i]["TransactionDate"].ToString();
                    GrdODMachine.Rows[i].Cells[2].Value = dt.Rows[i]["Type"].ToString();
                }
            }
        }

        private void btnShowAll_Click(object sender, EventArgs e)
        {
            txtStransno.Text = "";
            FillGrid();
        }

        private void GrdODMachine_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdODMachine.CurrentCell.ColumnIndex == 3)
            {
                StrAction = "Update";
                btnsubmit.Text = "&Update";
               // txtStransno.Text=Convert.ToString(GrdODMachine.CurrentRow.Cells[].Value)
               //.Text = (Convert.ToString(GrdOperation.CurrentRow.Cells["LocationCode"].Value));
               // TxtLocationName.Text = (Convert.ToString(GrdOperation.CurrentRow.Cells["LocationName"].Value));
               // string sp = (Convert.ToString(GrdOperation.CurrentRow.Cells["EntryNo"].Value));
               // string[] sps;
               // sps = sp.Split("/".ToCharArray());
               // TxtEntryNo.Text = sps[0].ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length));
               // TxtAccYear.Text = sps[1];
               // TxtIssueNo.Text = Convert.ToString(GrdOperation.CurrentRow.Cells["IssueNo"].Value);
                DisplayHeaderTable(Convert.ToString(GrdODMachine.CurrentRow.Cells[0].Value));
               // DisplayDtTable(Convert.ToString(GrdOperation.CurrentRow.Cells["EntryNo"].Value));
               // DisplayInnerTable(Convert.ToString(GrdOperation.CurrentRow.Cells["EntryNo"].Value));
                TabMach.SelectedTab = Add;
                SW.SWFormButtonStatus(this, "Update");
               // TbMatIssue.Focus();
            }
            else if (GrdODMachine.CurrentCell.ColumnIndex == 4)
            {
                 //if (MdlAuto.StrDelete == "0")
                 //       {
                 //           MessageBox.Show("Delete Not Allowed", SW.strCompanyName);
                 //           return;
                 //       }
                        //if (SW.ChkReverseData("This Item ", "Tbl_InpInspHd", "ProdNo", Convert.ToString(GrdOperation.CurrentRow.Cells["EntryNo"].Value), "", "", "Inprocess Inspection") == false)
                        //{
                        //    return;
                        //}
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.ODMachineselect(Convert.ToString(GrdODMachine.CurrentRow.Cells[0].Value),"","","","","","","","","",IncNo, "Delete","","");
                          //  DeleteDtData = BL.selectShearingProdEntry("Delete", "", Convert.ToString(GrdOperation.CurrentRow.Cells["LocationCode"].Value), Convert.ToString(GrdOperation.CurrentRow.Cells["EntryNo"].Value), "", "", Convert.ToString(GrdOperation.CurrentRow.Cells["IssueNo"].Value));
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show( DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                FillGrid();
                            }
                            else
                            {
                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                            }
                            CodeGenNew();
                           
                        }
            }
        }

        public void DisplayHeaderTable(String EntryNO)
        {
            try
            {
                DataTable dt = new DataTable();
                dt = BL.ODMachine(EntryNO, "", "", "", "", "", "", "", "", "", IncNo, "GET");

                if (dt.Rows.Count > 0)
                {
                    txttransno.Text=dt.Rows[0]["TransactionNo"].ToString().Substring(5,5);
                    TxtAccYear.Text = dt.Rows[0]["TransactionNo"].ToString().Substring(10, 9);
                    txtlocationcode.Text=dt.Rows[0]["LocationCode"].ToString();
                    txtlocationname.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", txtlocationcode.Text);
                    txttransdate.Text=Convert.ToDateTime(dt.Rows[0]["TransactionDate"]).ToString("dd/MM/yyyy");
                    CmbType.Text = dt.Rows[0]["Type"].ToString();
                    txtmachinecode.Text=dt.Rows[0]["MachineCode"].ToString();
                    txtmachinename.Text = SW.SWGet_Name("MachineName", "Tbl_MachineHd", "MachineCode", txtmachinecode.Text);
                    txtjobCard.Text = dt.Rows[0]["JobCardNo"].ToString();
                    txtitemcode.Text = dt.Rows[0]["ItemCode"].ToString();
                    txtitemname.Text = SW.SWGet_Name("ItemName", "ViwItemDetails", "ItemCode", txtitemcode.Text);
                    txtprocessqty.Text = dt.Rows[0]["ProcessQty"].ToString();
                    txtproduceqty.Text = dt.Rows[0]["ProducedQty"].ToString();
                    txtoperationcode.Text = dt.Rows[0]["OperationCode"].ToString();
                    txtoperationname.Text = SW.SWGet_Name("OperationName", "Tbl_Operation", "OperationCode", txtoperationcode.Text);
                    txtbin.Text = dt.Rows[0]["BinNo"].ToString();
                    txtacqty.Text = dt.Rows[0]["AcceptedQty"].ToString();
                   

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TabMach_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (TabMach.SelectedTab == Edit1)
            {
              //  SW.SWCntrlsClear(this);
                FillGrid();
                CodeGenNew();

            }
            else
            {
                if (StrAction == "Cancel")
                {
                    GrdODMachine.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    btnsubmit.Text = "&Submit";
                    CodeGenNew();
                }
            }
        }

        private void txtStransno_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("TransNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SpecialOperation");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtStransno_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {

                int keyCode = (int)Keys.F1;
                if (((int)e.KeyCode == keyCode) && e.KeyCode != Keys.Escape)
                {
                    Callsearch("TransNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SpecialOperation");
                    FrmV.Show(this);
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtStransno_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("TransNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SpecialOperation");
                    FrmV.Show(this);
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void btnGet_Click(object sender, EventArgs e)
        {
            GrdODMachine.Rows.Clear();
            DataTable dt = new DataTable();
            dt = BL.ODMachine(txtStransno.Text, "", CmbStype.Text,"", "", "", "", "", "", "", IncNo, "GETTRANS");
            if(dt.Rows.Count>0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdODMachine.Rows.Add();
                    GrdODMachine.Rows[i].Cells[0].Value = dt.Rows[i]["TransactionNo"].ToString();
                    GrdODMachine.Rows[i].Cells[1].Value = dt.Rows[i]["TransactionDate"].ToString();
                    GrdODMachine.Rows[i].Cells[2].Value = dt.Rows[i]["Type"].ToString();
                }
            }
        }

        private void btncancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("Production", "Shearing Production Entry");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);

                    GrdODMachine.Rows.Clear();

                    SW.SWCntrlsClear(this);
                    btnsubmit.Text = "&Submit";
                    StrAction = "Save";

                    CodeGenNew();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtacqty_Validated(object sender, EventArgs e)
        {
            if (!string.IsNullOrEmpty(txtacqty.Text))
            {
                if (Convert.ToDouble(txtproduceqty.Text) != Convert.ToDouble(txtacqty.Text))
                {
                    MessageBox.Show("Quantity Mismatched");
                    txtacqty.Clear();
                    return;
                }
            }
        }

        private void TabMach_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void txtacqty_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(txtacqty.Text, e);
        }

        private void txtacqty_KeyDown(object sender, KeyEventArgs e)
        {
            
        }

        private void txtlocationname_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SpecialOperation");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtlocationname_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {

                int keyCode = (int)Keys.F1;
                if (((int)e.KeyCode == keyCode) && e.KeyCode != Keys.Escape)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SpecialOperation");
                    FrmV.Show(this);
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtlocationname_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SpecialOperation");
                    FrmV.Show(this);
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

    }
}
