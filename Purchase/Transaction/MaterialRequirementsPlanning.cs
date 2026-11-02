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
    public partial class MaterialRequirementsPlanning : Form
    {
        SWOTCommon SW = new SWOTCommon();
        DbLayer db = new DbLayer();
        Blayer BL = new Blayer();
        String StrAction = "";
        int _intIncNo;
        String StrFlagtype, ErrorResult;
        DataTable DtData = new DataTable();
        DataTable DtAllocate = new DataTable();
        public MaterialRequirementsPlanning()
        {
            InitializeComponent();
        }

        private void button1_Click(object sender, EventArgs e)
        {
            GrdPurIndMrp.Rows.Clear();
            DataSet DS = new DataSet();
            DS = BL.MaterialRequirementsPlanning(CmbMonth.Text, TxtYear.Text, "Process");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdPurIndMrp.Rows.Add();
                    GrdPurIndMrp.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["PartCode"].ToString();
                    GrdPurIndMrp.Rows[i].Cells[1].Value = DS.Tables[0].Rows[i]["CustomerPartNo"].ToString();
                    GrdPurIndMrp.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["MainGroupName"].ToString();
                    GrdPurIndMrp.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["MaterialCode"].ToString();
                    GrdPurIndMrp.Rows[i].Cells[4].Value = DS.Tables[0].Rows[i]["MaterialName"].ToString();
                    GrdPurIndMrp.Rows[i].Cells[5].Value = DS.Tables[0].Rows[i]["MaterialPartNo"].ToString();
                    GrdPurIndMrp.Rows[i].Cells[6].Value = DS.Tables[0].Rows[i]["UOM"].ToString();
                    GrdPurIndMrp.Rows[i].Cells[7].Value = DS.Tables[0].Rows[i]["BomNoms"].ToString();
                    GrdPurIndMrp.Rows[i].Cells[8].Value = DS.Tables[0].Rows[i]["ScheduleQty"].ToString();
                    GrdPurIndMrp.Rows[i].Cells[9].Value = DS.Tables[0].Rows[i]["BomQty"].ToString();
                    GrdPurIndMrp.Rows[i].Cells[10].Value = DS.Tables[0].Rows[i]["InspQty"].ToString();
                    GrdPurIndMrp.Rows[i].Cells[11].Value = DS.Tables[0].Rows[i]["MainStockQty"].ToString();
                    GrdPurIndMrp.Rows[i].Cells[12].Value = DS.Tables[0].Rows[i]["MainStockNoms"].ToString();
                    GrdPurIndMrp.Rows[i].Cells[13].Value = DS.Tables[0].Rows[i]["WipQty"].ToString();
                    GrdPurIndMrp.Rows[i].Cells[14].Value = DS.Tables[0].Rows[i]["WipPerNoms"].ToString();
                    GrdPurIndMrp.Rows[i].Cells[15].Value = DS.Tables[0].Rows[i]["Finalstock"].ToString();
                    GrdPurIndMrp.Rows[i].Cells[16].Value = DS.Tables[0].Rows[i]["OnPurchase"].ToString();
                    GrdPurIndMrp.Rows[i].Cells[17].Value = DS.Tables[0].Rows[i]["ToBePurchase"].ToString();
                }
                SW.SWGridColor(GrdPurIndMrp);
                SW.SWRowHeaderNo(GrdPurIndMrp);
            }
        }

        private void GrdPurIndMrp_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }
        protected void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                _intIncNo = SW.SWGetMaxCode("Tbl_Mrp", "IncNo", "", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, "");
                TxtMrpNo.Text = "MRP"+ Convert.ToString(string.Format("{0:D5}", _intIncNo));
                TxtMrpDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
            }
        }

        private void MaterialRequirementsPlanning_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Purchase", "Material Requirements Planning");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            SW.SWFormColor(this);

            SW.SWGridColor(GrdPurIndMrp);
            SW.SWRowHeaderNo(GrdPurIndMrp);

            SW.SWGridColor(GrdMRp);
            SW.SWRowHeaderNo(GrdMRp);
            DtData.Columns.Add(new DataColumn("MrpNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("PartCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("CustomerPartNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("MainGroupName", typeof(string)));
            DtData.Columns.Add(new DataColumn("MaterialCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("MaterialName", typeof(string)));
            DtData.Columns.Add(new DataColumn("MaterialPartNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("UOM", typeof(string)));
            DtData.Columns.Add(new DataColumn("BomNoms", typeof(double)));
            DtData.Columns.Add(new DataColumn("ScheduleQty", typeof(double)));
            DtData.Columns.Add(new DataColumn("BomQty", typeof(double)));
            DtData.Columns.Add(new DataColumn("InspQty", typeof(double)));
            DtData.Columns.Add(new DataColumn("MainStockQty", typeof(double)));
            DtData.Columns.Add(new DataColumn("MainStockNoms", typeof(double)));
            DtData.Columns.Add(new DataColumn("WipQty", typeof(double)));
            DtData.Columns.Add(new DataColumn("WipPerNoms", typeof(double)));
            DtData.Columns.Add(new DataColumn("Finalstock", typeof(double)));
            DtData.Columns.Add(new DataColumn("OnPurchase", typeof(double)));
            DtData.Columns.Add(new DataColumn("ToBePurchase", typeof(double)));
            DtData.Columns.Add(new DataColumn("SlNo", typeof(int)));

            CodeGen();
            TxtYear.Text = DateTime.Now.Year.ToString();
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {

            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("Purchase", "Material Requirements Planning");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    GrdPurIndMrp.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    DtData.Clear();
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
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

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
               
                if (SW.ValidateForm(this))
                {
                    if (SW.SWGridValidate(GrdPurIndMrp))
                    {
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                            SW.SWFormButtonStatus(this, StrAction);
                            StrAction = "Save";
                            BtnSubmit.Text = "&Submit";
                            GrdPurIndMrp.Rows.Clear();
                            SW.SWCntrlsClear(this);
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
        public void ChangeRecord(String StrAction)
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void InsertTable(string FlagType)
        {
            if (StrAction == "Save")
            {
                CodeGen();
            }

            DataTable DtInsert = new DataTable();
            DataTable DtAllocate = new DataTable();

            string com = TxtMrpNo.Text + '/' + TxtAccYear.Text;
            DataRow DRow = null;



            for (int i = 0; i < GrdPurIndMrp.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["MrpNo"] = TxtMrpNo.Text + '/' + TxtAccYear.Text;
                DRow["PartCode"] = Convert.ToString(GrdPurIndMrp.Rows[i].Cells[0].Value);
                DRow["CustomerPartNo"] = Convert.ToString(GrdPurIndMrp.Rows[i].Cells[1].Value);
                DRow["MainGroupName"] = Convert.ToString(GrdPurIndMrp.Rows[i].Cells[2].Value);
                DRow["MaterialCode"] = Convert.ToString(GrdPurIndMrp.Rows[i].Cells[3].Value);
                DRow["MaterialName"] = Convert.ToString(GrdPurIndMrp.Rows[i].Cells[4].Value);
                DRow["MaterialPartNo"] = Convert.ToString(GrdPurIndMrp.Rows[i].Cells[5].Value);
                DRow["UOM"] = Convert.ToString(GrdPurIndMrp.Rows[i].Cells[6].Value);
                DRow["BomNoms"] = Convert.ToDouble(GrdPurIndMrp.Rows[i].Cells[7].Value);
                DRow["ScheduleQty"] = Convert.ToDouble(GrdPurIndMrp.Rows[i].Cells[8].Value);
                DRow["BomQty"] = Convert.ToDouble(GrdPurIndMrp.Rows[i].Cells[9].Value);
                DRow["InspQty"] = Convert.ToDouble(GrdPurIndMrp.Rows[i].Cells[10].Value);
                DRow["MainStockQty"] = Convert.ToDouble(GrdPurIndMrp.Rows[i].Cells[11].Value);
                DRow["MainStockNoms"] = Convert.ToDouble(GrdPurIndMrp.Rows[i].Cells[12].Value);
                DRow["WipQty"] = Convert.ToDouble(GrdPurIndMrp.Rows[i].Cells[13].Value);
                DRow["WipPerNoms"] = Convert.ToDouble(GrdPurIndMrp.Rows[i].Cells[14].Value);
                DRow["Finalstock"] = Convert.ToDouble(GrdPurIndMrp.Rows[i].Cells[15].Value);
                DRow["OnPurchase"] = Convert.ToDouble(GrdPurIndMrp.Rows[i].Cells[16].Value);
                DRow["ToBePurchase"] = Convert.ToDouble(GrdPurIndMrp.Rows[i].Cells[17].Value);
                DRow["SlNo"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            DtAllocate = DtData;


            DtInsert = BL.MaterialRequirementsPlanning1(TxtMrpNo.Text + "/" + TxtAccYear.Text, TxtMrpDate.Text, _intIncNo, TxtAccYear.Text,
            SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),TxtYear.Text,CmbMonth.Text, FlagType,DtAllocate
         
           );

           


            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("Mrp No" + " " + Convert.ToString(TxtMrpNo.Text) + " " + "" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                GrdPurIndMrp.Rows.Clear();
                SW.SWCntrlsClear(this);
               
                DtData.Clear();
                DtAllocate.Rows.Clear();

                SW.SetFunctionalrights("Purchase", "Material Requirements Planning");
                CodeGen();
                TxtYear.Text = DateTime.Now.Year.ToString();
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
            CodeGen();
            TxtYear.Text = DateTime.Now.Year.ToString();
        }
        private void FillGrid()
        {
            DataTable DS = new DataTable();
            DS = BL.MaterialRequirementsPlanning2("", SWOT_MFG.MdlAuto.StrAccYear, "Fill");

            int row = DS.Rows.Count;
            if (row > 0)
            {
                GrdMRp.AutoGenerateColumns = false;
                GrdMRp.DataSource = DS;
                SW.SWRowHeaderNo(GrdMRp);
            }
            else
            {
                GrdMRp.AutoGenerateColumns = false;
                GrdMRp.DataSource = DS;
                GrdMRp.Refresh();
            }

            
        }
        private void FillGrid1()
        {
            DataTable DS = new DataTable();
            DS = BL.MaterialRequirementsPlanning2("", SWOT_MFG.MdlAuto.StrAccYear, "ShowFill");


            int row = DS.Rows.Count;
            if (row > 0)
            {
                GrdMRp.AutoGenerateColumns = false;
                GrdMRp.DataSource = DS;
                SW.SWRowHeaderNo(GrdMRp);
            }
            else
            {
                GrdMRp.AutoGenerateColumns = false;
                GrdMRp.DataSource = DS;
                GrdMRp.Refresh();
            }

           
        }
        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "MrpNo":
                        SW.SWComSearch("select distinct MrpNo,MrpDate from Tbl_Mrp where Accyear='" + Convert.ToString(SWOT_MFG.MdlAuto.StrAccYear) + "' ",
                            "MrpNo", "MrpNo", "MrpDate", this, "where", "Mrp No", "Mrp Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                    case "MrpNo":
                        textBox1.Text = FrmView.listvar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void textBox1_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("MrpNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MaterialRequirementsPlanning");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void textBox1_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("MrpNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MaterialRequirementsPlanning");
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

        private void textBox1_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("MrpNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MaterialRequirementsPlanning");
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

        private void button1_Click_1(object sender, EventArgs e)
        {
            textBox1.Clear();
        }

        private void textBox1_TextChanged(object sender, EventArgs e)
        {
            try
            {
                textBox1.Clear();
                FillGrid1();
                textBox1.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void button3_Click(object sender, EventArgs e)
        {
            try
            {
                textBox1.Clear();
                FillGrid1();
                textBox1.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void button2_Click(object sender, EventArgs e)
        {
            try
            {
                textBox1.Clear();
                FillGrid1();
                textBox1.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayHeaderTable(String InwardNo)
        {
            try
            {
                DataSet DS = new DataSet();
                DS = BL.MaterialRequirementsPlanning(Convert.ToString(GrdMRp.CurrentRow.Cells["MrpNo"].Value), "", "SelectHd");
                if (DS.Tables[0].Rows.Count > 0)
                {
                    string[] no = InwardNo.Split('/');

                    TxtMrpNo.Text = no[0].Substring(no[0].Length - 6, 6);

                    if (Convert.ToString(DS.Tables[0].Rows[0]["MrpDate"]) == "")
                    {
                        TxtMrpDate.Text = "";
                    }
                    else
                    {
                        TxtMrpDate.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["MrpDate"]).ToString("dd/MM/yyyy");
                    }
                    TxtAccYear.Text = DS.Tables[0].Rows[0]["AccYear"].ToString();
                    TxtYear.Text = DS.Tables[0].Rows[0]["Year"].ToString();
                    CmbMonth.Text = DS.Tables[0].Rows[0]["Month"].ToString();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDtTable(String InwardNo)
        {
            try
            {
                GrdPurIndMrp.Rows.Clear();
                DataSet DS = new DataSet();
                DS = BL.MaterialRequirementsPlanning(Convert.ToString(GrdMRp.CurrentRow.Cells["MrpNo"].Value), "", "SelectDt");
                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        GrdPurIndMrp.Rows.Add();
                        GrdPurIndMrp.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["partcode"].ToString();
                        GrdPurIndMrp.Rows[i].Cells[1].Value = DS.Tables[0].Rows[i]["CustomerPartNo"].ToString();
                        GrdPurIndMrp.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["MainGroupName"].ToString();
                        GrdPurIndMrp.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["MaterialCode"].ToString();
                        GrdPurIndMrp.Rows[i].Cells[4].Value = DS.Tables[0].Rows[i]["MaterialName"].ToString();
                        GrdPurIndMrp.Rows[i].Cells[5].Value = DS.Tables[0].Rows[i]["MaterialPartNo"].ToString();
                        GrdPurIndMrp.Rows[i].Cells[6].Value = DS.Tables[0].Rows[i]["UOM"].ToString();
                        GrdPurIndMrp.Rows[i].Cells[7].Value = DS.Tables[0].Rows[i]["BomNoms"].ToString();
                        GrdPurIndMrp.Rows[i].Cells[8].Value = DS.Tables[0].Rows[i]["ScheduleQty"].ToString();
                        GrdPurIndMrp.Rows[i].Cells[9].Value = DS.Tables[0].Rows[i]["BomQty"].ToString();
                        GrdPurIndMrp.Rows[i].Cells[10].Value = DS.Tables[0].Rows[i]["InspQty"].ToString();
                        GrdPurIndMrp.Rows[i].Cells[11].Value = DS.Tables[0].Rows[i]["MainStockQty"].ToString();
                        GrdPurIndMrp.Rows[i].Cells[12].Value = DS.Tables[0].Rows[i]["MainStockNoms"].ToString();
                        GrdPurIndMrp.Rows[i].Cells[13].Value = DS.Tables[0].Rows[i]["WipQty"].ToString();
                        GrdPurIndMrp.Rows[i].Cells[14].Value = DS.Tables[0].Rows[i]["WipPerNoms"].ToString();
                        GrdPurIndMrp.Rows[i].Cells[15].Value = DS.Tables[0].Rows[i]["Finalstock"].ToString();
                        GrdPurIndMrp.Rows[i].Cells[16].Value = DS.Tables[0].Rows[i]["OnPurchase"].ToString();
                        GrdPurIndMrp.Rows[i].Cells[17].Value = DS.Tables[0].Rows[i]["ToBePurchase"].ToString();
                    }

                    SW.SWGridColor(GrdPurIndMrp);
                    SW.SWRowHeaderNo(GrdPurIndMrp);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void GrdMRp_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {

                 if (GrdMRp.CurrentCell.ColumnIndex == 2)
                    {
                        SW.SetFunctionalrights("Purchase", "Material Requirements Planning");
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";

                        string sp = Convert.ToString(GrdMRp.CurrentRow.Cells["MrpNo"].Value);
                        string[] no = sp.Split('/');
                        TxtMrpNo.Text = no[0].Substring(no[0].Length - 6, 6);

                        DisplayHeaderTable(Convert.ToString(GrdMRp.CurrentRow.Cells["MrpNo"].Value));

                        DisplayDtTable(Convert.ToString(GrdMRp.CurrentRow.Cells["MrpNo"].Value));


                        tabControl1.SelectedTab = TabAdd;
                        SW.SWFormButtonStatus(this, "Update");
                    }
                 else if (GrdMRp.CurrentCell.ColumnIndex == 3)
                    {
                        StrAction = "Delete";
                        SW.SetFunctionalrights("Purchase", "Material Requirements Planning");
                        
                       
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();


                                DeleteDtData = BL.MaterialRequirementsPlanning2(Convert.ToString(GrdMRp.CurrentRow.Cells["MrpNo"].Value), "", "Delete");
                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                if (StrDeleteErrorResult == "547")
                                {
                                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                }
                                else if (StrDeleteErrorResult == "No Error")
                                {
                                    MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    textBox1.Clear();
                                    FillGrid();

                                }
                                else
                                {
                                    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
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

        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (tabControl1.SelectedTab.Text == "Edit")
                {
                    GrdPurIndMrp.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    textBox1.ReadOnly = true;
                    TxtYear.Text = DateTime.Now.Year.ToString();

                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        GrdPurIndMrp.Rows.Clear();
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                       // SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                        CodeGen();
                        TxtYear.Text = DateTime.Now.Year.ToString();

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

        private void TxtMrpDate_TextChanged(object sender, EventArgs e)
        {

        }

    }
}
