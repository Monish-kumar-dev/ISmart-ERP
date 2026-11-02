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
    public partial class BatchCreation_Flow_Process : Form
    {

        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        public BatchCreation_Flow_Process()
        {
            InitializeComponent();
        }

        private void textBox1_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("PartNo");
                FrmView FrmV = new FrmView(this, "BatchCreation_Flow_Process");
                FrmV.Show(this);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }


        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "PartNo":
                        textBox1.Text = FrmView.listvar;
                        txtpartname.Text = FrmView.ListSubVar;
                     
                        flowgrid.Focus();
                        break;


                    case "FlowPartNo":
                        TxtSpartCode.Text = FrmView.listvar;
                        break;

                    case "OperNo":
                        int RowCount = flowgrid.RowCount;
                        if ((flowgrid.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReapted(flowgrid, FrmView.listvar, 0))
                            {
                                RowCount = flowgrid.RowCount;
                                flowgrid.Rows.Add();
                                flowgrid.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar.Trim();
                                flowgrid.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                              
                                flowgrid.Rows[RowCount - 1].Cells[2].Selected = true;
                                flowgrid.CurrentCell = flowgrid.Rows[RowCount - 1].Cells[2];
                            }
                            else
                            {
                                MessageBox.Show("This Operation Code already Exist", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReapted(flowgrid, FrmView.listvar, 0))
                            {
                                flowgrid.CurrentRow.Cells[0].Value = FrmView.listvar.Trim();
                                flowgrid.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                                flowgrid.CurrentRow.Cells[2].Selected = true;
                                flowgrid.CurrentCell = flowgrid.CurrentRow.Cells[2];
                            }
                            else
                            {
                                MessageBox.Show("This Operation Code already Exist", SW.strCompanyName);
                            }
                        }
                        break;
                }
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "PartNo":
                        SW.SWComSearch("select distinct ItemCode,ItemName,customerpartno from tbl_ItemHd  where ItemCode not in(select ItemCode from Tbl_batchProcessHd) and (Inactivate='0' or Inactivate is null) ", "PartNo", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "customerpartno", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        
                        break;

                    case "OperNo":
                        SW.SWComSearch("select OperationCode,OperationName from Tbl_Operation", "OperNo", "OperationCode", "OperationName", this, "", "Operation Code", "Operation Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;


                    case "FlowPartNo":
                        SW.SWComSearch("select distinct a.ItemCode,b.ItemName,b.CustomerPartNo from Tbl_batchProcessHd a,Tbl_ItemHd b where a.Itemcode=b.ItemCode and (b.Inactivate='0'or b.Inactivate is null) ", "FlowPartNo", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                }
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void flowgrid_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void flowgrid_CellValidated(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                string allow = "";

                if (MdlAuto.BomApprove == 0)
                {
                    if (flowgrid.Rows.Count > 1)
                    {
                        int r = flowgrid.RowCount;
                        allow = Convert.ToString(flowgrid.Rows[r - 2].Cells[3].Value);
                    }
                    if ((Convert.ToString(flowgrid.CurrentRow.Cells[0].Value) != "") && (flowgrid.CurrentRow.Cells[0].Value != null))
                    {
                        flowgrid.CurrentRow.Cells[3].ReadOnly = false;
                        string status = Convert.ToString(flowgrid.CurrentRow.Cells[3].Value);
                        string final;
                        string Name;
                        string a;

                        if (status == "SemiFinished")
                        {
                            final = textBox1.Text + "-" + Convert.ToString(flowgrid.CurrentRow.Cells[0].Value);
                            Name = txtpartname.Text + "-" + Convert.ToString(flowgrid.CurrentRow.Cells[1].Value);
                            flowgrid.CurrentRow.Cells[4].Value = final.ToString();
                            flowgrid.CurrentRow.Cells[5].Value = Name.ToString();
                        }
                        else if (status == "Finished")
                        {
                            final = textBox1.Text;
                            Name = txtpartname.Text;
                            a = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", textBox1.Text);
                            flowgrid.CurrentRow.Cells[4].Value = final.ToString();
                            flowgrid.CurrentRow.Cells[5].Value = Name.ToString();
        


                        }
                    }
                    else
                    {
                        flowgrid.CurrentRow.Cells[3].ReadOnly = true;
                    }
                }


            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void flowgrid_CellDoubleClick_1(object sender, DataGridViewCellEventArgs e)
        {
            if (flowgrid.CurrentCell.ColumnIndex == 0)
            {
                flowgrid.CurrentRow.ReadOnly = false;
                Callsearch("OperNo");
                FrmView FrmV = new FrmView(this, "BatchCreation_Flow_Process");
                FrmV.Show(this);
            }
        }


        private void FillGrid1()
        {
            try
            {
                DataTable Dt = new DataTable();
                Dt = BL.FlowDetails("Fill1", "", 0, "", "");

                if (Dt.Rows.Count > 0)
                {
                    GrdSFlowProcess.AutoGenerateColumns = false;
                    GrdSFlowProcess.DataSource = Dt;
                    SW.SWRowHeaderNo(GrdSFlowProcess);
                }
                else
                {
                    GrdSFlowProcess.DataSource = Dt;
                    GrdSFlowProcess.Refresh();
                }
 

            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtSpartCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("FlowPartNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BatchCreation_Flow_Process");
                FrmV.Show(this);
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
                TxtSpartCode.Clear();
                FillGrid1();
                TxtSpartCode.Focus();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayHeaderTable(String Type, String PartNo, int RevNo)
        {
            try
            {
                DataTable dtH = new DataTable();
                dtH = BL.processDetails(Type, PartNo, 0, "", "");
                if (dtH.Rows.Count > 0)
                {
                    textBox1.Text = dtH.Rows[0]["ItemCode"].ToString();
                    txtpartname.Text = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", textBox1.Text);
                  //  txtCustRev.Text = RevNo.ToString();

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDtTable(string Type, string PartCode, int RevNo)
        {
            try
            {
                DataTable DT = new DataTable();
                DT = BL.processDetails(Type, PartCode, RevNo, "", "");
                if (DT.Rows.Count > 0)
                {
                    flowgrid.Rows.Clear();

                    for (int i = 0; i <= DT.Rows.Count - 1; i++)
                    {
                        flowgrid.Rows.Add();
                        flowgrid.Rows[i].Cells[0].Value = DT.Rows[i]["OpCode"].ToString();
                        flowgrid.Rows[i].Cells[1].Value = SW.SWGet_Name("OperationName", "Tbl_Operation", "OperationCode", Convert.ToString(flowgrid.Rows[i].Cells[0].Value));
                        flowgrid.Rows[i].Cells[2].Value = DT.Rows[i]["OpCategory"].ToString();
                        flowgrid.Rows[i].Cells[3].Value = DT.Rows[i]["Status"].ToString();
        
                        flowgrid.Rows[i].Cells[4].Value = DT.Rows[i]["RetItemCode"].ToString();
                        flowgrid.Rows[i].Cells[5].Value = DT.Rows[i]["RetItemName"].ToString();
                        flowgrid.Rows[i].Cells[6].Value = DT.Rows[i]["BatchQty"].ToString();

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
            try
            {
                DataTable Dt = new DataTable();
                Dt = BL.processDetails("Fill", "", 0, "", "");

                if (Dt.Rows.Count > 0)
                {
                    GrdSFlowProcess.AutoGenerateColumns = false;
                    GrdSFlowProcess.DataSource = Dt;
                    SW.SWRowHeaderNo(GrdSFlowProcess);
                }
                else
                {
                    GrdSFlowProcess.DataSource = Dt;
                    GrdSFlowProcess.Refresh();
                }
      
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }
        private void GrdSFlowProcess_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdSFlowProcess.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdSFlowProcess.CurrentCell.ColumnIndex == 4)
                    {
                        if (MdlAuto.ModuleName == "Production")
                        {
                            SW.SetFunctionalrights("Production", "Flow Process");
                        }

                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        textBox1.Text = Convert.ToString(GrdSFlowProcess.CurrentRow.Cells[0].Value);
                        txtpartname.Text = Convert.ToString(GrdSFlowProcess.CurrentRow.Cells[1].Value);

                        ChkRev.Visible = true;
     
                       
                        DisplayHeaderTable("SelectHd", textBox1.Text, Convert.ToInt32(GrdSFlowProcess.CurrentRow.Cells[3].Value));
                        DisplayDtTable("SelectDt", textBox1.Text, Convert.ToInt32(GrdSFlowProcess.CurrentRow.Cells[3].Value));

                        tabControl1.SelectedTab = tabPage1;
                        flowgrid.Focus();
                    
                        SW.SWFormButtonStatus(this, "Update");

                    }
                    else if (GrdSFlowProcess.CurrentCell.ColumnIndex == 5)
                    {
                        if (MdlAuto.ModuleName == "Production")
                        {
                            SW.SetFunctionalrights("Production", "Flow Process");
                        }

                        //frmFlowProcess_Activated("", e);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }
                        if (SW.ChkReverseData("This Item ", "Tbl_FlowProApproval", "ItemCode", (Convert.ToString(GrdSFlowProcess.CurrentRow.Cells[0].Value)), "RevNo", (Convert.ToString(GrdSFlowProcess.CurrentRow.Cells[3].Value)), "FlowProcess Approval") == true)
                        {

                            if (SW.ChkReverseData("This Item ", "ViwJobCard", "SubItemCode", (Convert.ToString(GrdSFlowProcess.CurrentRow.Cells[0].Value)), "ProcessRevisionNo", (Convert.ToString(GrdSFlowProcess.CurrentRow.Cells[3].Value)), "JobCard Screen") == true)
                            {

                                if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    String StrDeleteErrorResult;
                                    textBox1.Text = Convert.ToString(GrdSFlowProcess.CurrentRow.Cells[0].Value);
                                    txtpartname.Text = Convert.ToString(GrdSFlowProcess.CurrentRow.Cells[1].Value);
                                  //  DisplayHeaderTable("SelectHd", textBox1.Text, Convert.ToInt32(GrdSFlowProcess.CurrentRow.Cells[3].Value));
                                  //  DisplayDtTable("SelectDt", textBox1.Text, Convert.ToInt32(GrdSFlowProcess.CurrentRow.Cells[3].Value));
                                    //if (Convert.ToString(GrdSFlowProcess.CurrentRow.Cells[0].Value) != "")
                                    //{
                                    //    for (int i = 0; i < flowgrid.RowCount - 1; i++)
                                    //    {
                                    //        if (Convert.ToString(flowgrid.Rows[i].Cells[19].Value) != "")
                                    //        {
                                    //            if (txtCustRev.Text == "")
                                    //            {
                                    //                txtCustRev.Text = "0";
                                    //            }

                                    //            string sp1 = Convert.ToString(flowgrid.Rows[i].Cells[19].Value);
                                    //            string[] sps1;
                                    //            sps1 = sp1.Split(".".ToCharArray());
                                    //            string fileName = textBox1.Text + Convert.ToString(Convert.ToString(flowgrid.Rows[i].Cells[7].Value) + txtCustRev.Text);
                                    //            //+ FileExtension;
                                    //            string ExsitFile = System.IO.Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().Location) + "\\FlowProcessDrawingNo\\" + fileName + "." + sps1.Last();
                                    //            try
                                    //            {
                                    //                System.IO.File.Delete(ExsitFile);
                                    //            }
                                    //            catch (System.IO.IOException e1)
                                    //            {
                                    //                Console.WriteLine(e1.Message);
                                    //                return;
                                    //            }
                                    //        }
                                    //    }


                                    //}

                                    DataTable DeleteDtData = new DataTable();
                                    DeleteDtData = BL.processDetails("Delete", Convert.ToString(GrdSFlowProcess.CurrentRow.Cells[0].Value), Convert.ToInt32(GrdSFlowProcess.CurrentRow.Cells[3].Value), "", "");
                                    StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                    if (StrDeleteErrorResult == "547")
                                    {
                                        MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                    }
                                    else if (StrDeleteErrorResult == "No Error")
                                    {
                                        MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                        TxtSpartCode.Clear();
                                        FillGrid();
                                        flowgrid.Rows.Clear();
                                        SW.SWCntrlsClear(this);
                                        BtnSubmit.Text = "&Submit";
                                        StrAction = "Save";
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
            }
            catch (Exception ex)
            {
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

                    if (SW.ValidateForm(this))
                    {
                        if (SW.SWGridValidate(flowgrid))
                        {
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                                SW.SWExecuteQuery("truncate table Tbl_SubassemblyTmp");
                            }
                        }
                    }
                }

                else
                {
                    StrAction = "Update";

                    if (SW.ValidateForm(this))
                    {
                        if (SW.SWGridValidate(flowgrid))
                        {
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                                SW.SWExecuteQuery("truncate table Tbl_SubassemblyTmp");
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


        private void ChangeRecord(String StrAction)
        {
            try
            {
                String StrFlagtype = "";
                if (StrAction == "Save")
                {
                    StrFlagtype = "Insert";
                    InsertHeader(StrFlagtype);
                }
                else if (StrAction == "Update")
                {
                    StrFlagtype = "Update";
                    InsertHeader(StrFlagtype);
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }


        private void InsertHeader(String Type)
        {
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("OpCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("OpCategory", typeof(String)));
            DtData.Columns.Add(new DataColumn("Status", typeof(String)));
          
            DtData.Columns.Add(new DataColumn("RetItemCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("RetItemName", typeof(String)));

            DtData.Columns.Add(new DataColumn("BatchQty", typeof(String)));
            DtData.Columns.Add(new DataColumn("SINo", typeof(int)));

            for (int i = 0; i < flowgrid.RowCount - 1; i++)
            {

                DRow = DtData.NewRow();
                DRow["ItemCode"] = textBox1.Text;
                DRow["OpCode"] = Convert.ToString(flowgrid.Rows[i].Cells[0].Value);
                DRow["OpCategory"] = Convert.ToString(flowgrid.Rows[i].Cells[2].Value);
                DRow["Status"] = Convert.ToString(flowgrid.Rows[i].Cells[3].Value);
                DRow["RetItemCode"] = Convert.ToString(flowgrid.Rows[i].Cells[4].Value);
                DRow["RetItemName"] = Convert.ToString(flowgrid.Rows[i].Cells[5].Value);
                DRow["BatchQty"] = Convert.ToString(flowgrid.Rows[i].Cells[6].Value);
                DRow["SINo"] = Convert.ToInt16(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            string Srevflag = "";
            if (ChkRev.Checked == true)
            {
                Srevflag = "1";
            }
            else
            {
                Srevflag = "0";
            }

            DtInsert = BL.BatchFlow(Type, textBox1.Text, txtCustRev.Text, txtRevDt.Text, txtRevisionReason.Text, SWOT_MFG.MdlAuto.StrUserName,
        (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),
        DtAllocate, Srevflag);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                if (MdlAuto.ModuleName == "Production")
                {
                    SW.SetFunctionalrights("Production", "Flow Process");
                }

                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();

                flowgrid.Rows.Clear();
                SW.SWCntrlsClear(this);

                flowgrid.Visible = true;
                textBox1.Focus();
              
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }


        public void revfalse()
        {
            ChkRev.Visible = false;
            txtRevDt.Visible = false;
            txtCustRev.Visible = false;
            txtRevisionReason.Visible = false;
            LblRevNo.Visible = false;
            lblRevReason.Visible = false;
            DTP1.Visible = false;
            LblRevDate.Visible = false;
 
        }
        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {

                if (tabControl1.SelectedTab.Text == "Edit")
                {

                    SW.SWCntrlsClear(this);
                    flowgrid.Rows.Clear();
                    StrAction = "Save";
                    FillGrid();
                    StrAction = "Cancel";
                    ChkRev.Visible = false;
                    revfalse();
                    if (MdlAuto.ModuleName == "Production")
                    {
                        SW.SetFunctionalrights("Production", "Flow Process");
                    }

                    SW.SWFormButtonStatus(this, "Cancel");
                    SW.SWExecuteQuery("truncate table Tbl_SubassemblyTmp");
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        SW.SWCntrlsClear(this);
                        flowgrid.Rows.Clear();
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

        private void ChkRev_CheckedChanged(object sender, EventArgs e)
        {
            LblRevNo.Visible = true;
            lblRevReason.Visible = true;
            LblRevDate.Visible = true;
            DTP1.Visible = true;
            txtRevDt.Visible = true;
            txtRevDt.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
            txtRevisionReason.Visible = true;
            txtCustRev.Visible = true;

            int count = 0;
            SqlConnection con;
            con = SW.SwotConnection();
            con.Open();
            DataSet DS = new DataSet();
            SqlDataAdapter SDA = new SqlDataAdapter("select MAX(CONVERT(numeric(18,0),RevNo)) as 'RevNo' from Tbl_batchProcessRev where ItemCode='" + textBox1.Text + "'", con);
            SDA.Fill(DS, "Tbl_FlowProcessRev");
            int row = DS.Tables[0].Rows.Count;
            for (int i = 0; i < row; i++)
            {
                if (DS.Tables[0].Rows[i]["RevNo"] == DBNull.Value)
                {
                    count = 1;
                }
                else
                {
                    count = Convert.ToInt32(DS.Tables[0].Rows[i]["RevNo"].ToString());
                    count += 1;
                }
            }
            txtCustRev.Text = count.ToString();
            con.Close();
            txtRevDt.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
        }

        private void BatchCreation_Flow_Process_Load(object sender, EventArgs e)
        {

        }


    }
}
