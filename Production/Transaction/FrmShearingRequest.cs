using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.Data.OleDb;

namespace SWOT_MFG
{
    public partial class FrmShearingRequest : Form
    {
        SWOTCommon SW = new SWOTCommon();
        SWOTCommonNew Sw = new SWOTCommonNew();
        Blayer BL = new Blayer();

        int _intIncNo;
        String StrAction, ErrorResult, StrSql;
        DataTable DtData = new DataTable();
        DataTable DtData1 = new DataTable();
        DataTable DtData2 = new DataTable();
        DataTable DtData72 = new DataTable();
        DataRow DRow1, DRow2, DRow72;
        DataTable DtAllocate = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        DataTable DtAllocate2 = new DataTable();
        DataTable DtAllocate72 = new DataTable();
        bool Flag = true;
        // DataRow DRow2;
        Double OldQty = 0;
        double Amtwords = 0.00;
        DataTable DtData5 = new DataTable();
        DataTable DtData6 = new DataTable();
        DataTable DtAllocate5 = new DataTable();
        DataTable DtAllocate6 = new DataTable();
        DataTable DtAllocate8 = new DataTable();
        DataTable Dtcheck = new DataTable();
        DataTable DtData8 = new DataTable();
        DataRow DRow5 = null;
        DataRow DRow6 = null;
        DataRow DRow8 = null;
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

        public FrmShearingRequest()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        protected void CodeGen()
        {
            try
            {
                if (BtnSubmit.Text == "&Submit" && TxtLocationCode.Text != "")
                {
                    TxtAccYear.Text = MdlAuto.StrAccYearNew;
                    _intIncNo = SW.SWGetMaxCode1("Tbl_ShearingReqHd", "IncNo", "LocationCode", TxtLocationCode.Text, "AccYear", TxtAccYear.Text);
                    TxtEntryno.Text = "SH" + Convert.ToString(string.Format("{0:D5}", _intIncNo));
                    TxtEntryDt.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        protected void CodeGenNew()
        {
            try
            {
                if (BtnSubmit.Text == "&Submit" && TxtLocationCode.Text != "")
                {
                    if (string.IsNullOrEmpty(TxtAccYear.Text))
                    {
                        return;
                    }
                    _intIncNo = SW.SWGetMaxCode1("Tbl_ShearingReqHd", "IncNo", "LocationCode", TxtLocationCode.Text, "AccYear", TxtAccYear.Text);
                    TxtEntryno.Text = "SH" + Convert.ToString(string.Format("{0:D5}", _intIncNo));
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
                else if (StrAction == "Delete")
                {
                    StrFlagtype = "Delete";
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

        private void InsertTable(String Type)
        {
            try
            {
                if (StrAction == "Save")
                {
                    CodeGenNew();
                }

                DataTable DtInsert = new DataTable();
                DataTable DtData = new DataTable();
                DataTable DtData1 = new DataTable();
                DataTable DtData2 = new DataTable();

                DataTable DtAllocate = new DataTable();
                DataTable DtAllocate1 = new DataTable();
                DataTable DtAllocate2 = new DataTable();

                string com = TxtLocationCode.Text + TxtEntryno.Text + "/" + TxtAccYear.Text;
                DataRow DRow = null;
                DtData.Columns.Add(new DataColumn("RequestNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData.Columns.Add(new DataColumn("ItemName", typeof(string)));
                DtData.Columns.Add(new DataColumn("Uom", typeof(string)));
                DtData.Columns.Add(new DataColumn("Qty", typeof(string)));
                DtData.Columns.Add(new DataColumn("SINO", typeof(int)));

                for (int i = 0; i < GrdPrd.RowCount - 1; i++)
                {
                    DRow = DtData.NewRow();
                    DRow["RequestNo"] = Convert.ToString(com);
                    DRow["ItemCode"] = Convert.ToString(GrdPrd.Rows[i].Cells[0].Value);
                    DRow["ItemName"] = Convert.ToString(GrdPrd.Rows[i].Cells[1].Value);
                    DRow["Uom"] = Convert.ToString(GrdPrd.Rows[i].Cells[2].Value);
                    DRow["Qty"] = Convert.ToString(GrdPrd.Rows[i].Cells[3].Value);
                    DRow["SINO"] = Convert.ToInt32(i + 1);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }

                DataRow DRow1 = null;
                DtData1.Columns.Add(new DataColumn("RequestNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData1.Columns.Add(new DataColumn("BlankCode", typeof(string)));
                DtData1.Columns.Add(new DataColumn("BlankName", typeof(string)));
                DtData1.Columns.Add(new DataColumn("Uom", typeof(string)));
                DtData1.Columns.Add(new DataColumn("NeedQty", typeof(string)));
                DtData1.Columns.Add(new DataColumn("NeedQtyKgs", typeof(string)));
                DtData1.Columns.Add(new DataColumn("StockQty", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ProduceQty", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ProduceQtyKgs", typeof(string)));
                DtData1.Columns.Add(new DataColumn("SINO", typeof(int)));

                for (int i = 0; i < GrdPart.RowCount - 1; i++)
                {
                    DRow1 = DtData1.NewRow();
                    DRow1["RequestNo"] = Convert.ToString(com);
                    DRow1["ItemCode"] = Convert.ToString(GrdPrd.Rows[i].Cells[0].Value);
                    DRow1["BlankCode"] = Convert.ToString(GrdPart.Rows[i].Cells[0].Value);
                    DRow1["BlankName"] = Convert.ToString(GrdPart.Rows[i].Cells[1].Value);
                    DRow1["Uom"] = Convert.ToString(GrdPart.Rows[i].Cells[2].Value);
                    DRow1["NeedQty"] = Convert.ToString(GrdPart.Rows[i].Cells[3].Value);
                    DRow1["NeedQtyKgs"] = Convert.ToString(GrdPart.Rows[i].Cells[4].Value);
                    DRow1["StockQty"] = Convert.ToString(GrdPart.Rows[i].Cells[5].Value);
                    DRow1["ProduceQty"] = Convert.ToString(GrdPart.Rows[i].Cells[6].Value);
                    DRow1["ProduceQtyKgs"] = Convert.ToString(GrdPart.Rows[i].Cells[7].Value);
                    DRow1["SINO"] = Convert.ToInt32(i + 1);
                    DtData1.Rows.Add(DRow1);
                    DtAllocate1 = DtData1;
                }

                DataRow DRow2 = null;
                DtData2.Columns.Add(new DataColumn("RequestNo", typeof(string)));
                DtData2.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData2.Columns.Add(new DataColumn("BlankCode", typeof(string)));
                DtData2.Columns.Add(new DataColumn("MatCode", typeof(string)));
                DtData2.Columns.Add(new DataColumn("MatName", typeof(string)));
                DtData2.Columns.Add(new DataColumn("Uom", typeof(string)));
                DtData2.Columns.Add(new DataColumn("Qty", typeof(string)));
                DtData2.Columns.Add(new DataColumn("Length", typeof(string)));
                DtData2.Columns.Add(new DataColumn("Width", typeof(string)));
                DtData2.Columns.Add(new DataColumn("Thickness", typeof(string)));
                DtData2.Columns.Add(new DataColumn("LayoutNo", typeof(string)));
                DtData2.Columns.Add(new DataColumn("SINO", typeof(int)));
                DtData2.Columns.Add(new DataColumn("ComponentType", typeof(string)));
                DtData2.Columns.Add(new DataColumn("ShearingPlanNo", typeof(string)));

                for (int i = 0; i < GrdMaterial.RowCount - 1; i++)
                {
                    DRow2 = DtData2.NewRow();
                    DRow2["RequestNo"] = Convert.ToString(com);
                    //DRow2["ItemCode"] = Convert.ToString(GrdPrd.Rows[i].Cells[0].Value);
                    //DRow2["BlankCode"] = Convert.ToString(GrdPart.Rows[i].Cells[0].Value);
                    DRow2["MatCode"] = Convert.ToString(GrdMaterial.Rows[i].Cells[0].Value);
                    DRow2["MatName"] = Convert.ToString(GrdMaterial.Rows[i].Cells[1].Value);
                    DRow2["Uom"] = Convert.ToString(GrdMaterial.Rows[i].Cells[2].Value);
                    DRow2["Qty"] = Convert.ToString(GrdMaterial.Rows[i].Cells[4].Value);
                    DRow2["Length"] = Convert.ToString(GrdMaterial.Rows[i].Cells[5].Value);
                    DRow2["Width"] = Convert.ToString(GrdMaterial.Rows[i].Cells[6].Value);
                    DRow2["Thickness"] = Convert.ToString(GrdMaterial.Rows[i].Cells[7].Value);
                    DRow2["LayoutNo"] = Convert.ToString(GrdMaterial.Rows[i].Cells[11].Value);
                    DRow2["SINO"] = Convert.ToInt32(i + 1);
                    DRow2["ComponentType"] = Convert.ToString(GrdMaterial.Rows[i].Cells[13].Value);
                    DRow2["ShearingPlanNo"] = Convert.ToString(GrdMaterial.Rows[i].Cells[15].Value);
                    DtData2.Rows.Add(DRow2);
                    DtAllocate2 = DtData2;
                }
                DtAllocate5 = DtData5;
                DtAllocate6 = DtData6;
                DtAllocate8 = DtData8;
                DtAllocate72 = DtData72;

             DtInsert = BL.ShearingReq(com.ToString(), TxtEntryDt.Text, _intIncNo.ToString(), TxtAccYear.Text, SWOT_MFG.MdlAuto.StrUserName,
               (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), Type, DtAllocate, DtAllocate1, DtAllocate2,
               TxtLocationCode.Text, CmbType.Text, TxtCustCode.Text, DtAllocate5, DtAllocate6, DtAllocate8, DtAllocate72, textBox1.Text, textBox2.Text);

                ErrorResult = BL.checkErrorinDatatable(DtInsert);
                if (ErrorResult == "No Error" || ErrorResult == "No Records")
                {
                    MessageBox.Show("Entry No : " + Convert.ToString(TxtEntryno.Text) + " " + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                    DtData.Rows.Clear();
                    DtData1.Rows.Clear();
                    DtData2.Rows.Clear();

                    DtData5.Rows.Clear();
                    DtData6.Rows.Clear();
                    DtData8.Rows.Clear();
                    GrdMaterial.Rows.Clear();
                    GrdPart.Rows.Clear();
                    GrdPrd.Rows.Clear();
                    GrdIssueItem.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    SW.SetFunctionalrights("Production", "Shearing Request");
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    TxtLocationCode.Focus();
                    //CmbType.SelectedIndex = -1;
                    CmbType.Text = "Manufacturing";
                    LblCustCode.Visible = false;
                    TxtCustCode.Visible = false;
                    TxtCustName.Visible = false;
                    //TxtFrom.Text = "01/04/" + SW.AccountYear().Substring(0, 4);
                    //TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    //FillGrid(); 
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

        public void DisplayIssueTable(String DesMemoNo, String Type)
        {
            
        }

        private void MainVisibleStatus(String Status, Form Frm)
        {
            try
            {
                if (Status == "Disable")
                {
                    foreach (Control ReadOblyFl in Frm.Controls)
                    {
                        if (ReadOblyFl is TextBox)
                            ((TextBox)ReadOblyFl).Visible = false;
                    }
                    foreach (Control ReadOblyFl in Frm.Controls)
                    {
                        if (ReadOblyFl is Label)
                            ((Label)ReadOblyFl).Visible = false;
                    }
                    foreach (Control ReadOblyFl in Frm.Controls)
                    {
                        if (ReadOblyFl is ComboBox)
                            ((ComboBox)ReadOblyFl).Visible = false;
                    }
                    foreach (Control ReadOblyFl in Frm.Controls)
                    {
                        if (ReadOblyFl is DateTimePicker)
                            ((DateTimePicker)ReadOblyFl).Visible = false;
                    }
                    foreach (Control ReadOblyFl in Frm.Controls)
                    {
                        if (ReadOblyFl is Button)
                            ((Button)ReadOblyFl).Visible = false;
                    }
                }
                else if (Status == "Enable")
                {
                    foreach (Control ReadOblyFl in Frm.Controls)
                    {
                        if (ReadOblyFl is TextBox)
                            ((TextBox)ReadOblyFl).Visible = true;
                    }
                    foreach (Control ReadOblyFl in Frm.Controls)
                    {
                        if (ReadOblyFl is Label)
                            ((Label)ReadOblyFl).Visible = true;
                    }
                    foreach (Control ReadOblyFl in Frm.Controls)
                    {
                        if (ReadOblyFl is ComboBox)
                            ((ComboBox)ReadOblyFl).Visible = true;
                    }
                    foreach (Control ReadOblyFl in Frm.Controls)
                    {
                        if (ReadOblyFl is DateTimePicker)
                            ((DateTimePicker)ReadOblyFl).Visible = true;
                    }
                    foreach (Control ReadOblyFl in Frm.Controls)
                    {
                        if (ReadOblyFl is Button)
                            ((Button)ReadOblyFl).Visible = true;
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

        private void InnerDataDel(DataTable DT1)
        {
            try
            {
                string VntSchNo;
                VntSchNo = TxtLocationCode.Text + TxtEntryno.Text + "/" + TxtAccYear.Text;
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        string MachineCode = Convert.ToString(GrdPrd.CurrentRow.Cells[0].Value);
                        if ((DtData1.Rows[j - 1]["ProductionNo"].ToString() == VntSchNo & DtData1.Rows[j - 1]["MachineCode"].ToString() == MachineCode))
                        {
                            DtData1.Rows.Remove(DtData1.Rows[j - 1]);
                        }
                        j -= 1;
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
        private void InnerDataDel8(DataTable DT1)
        {
            try
            {
                string VntSchNo;
                VntSchNo = TxtLocationCode.Text + TxtEntryno.Text + "/" + TxtAccYear.Text;
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        string Mainitemcode = Convert.ToString(GrdMaterial.CurrentRow.Cells[0].Value);
                        if ((DT1.Rows[j - 1]["MainItemCode"].ToString() == Mainitemcode))
                        {
                            DT1.Rows.Remove(DT1.Rows[j - 1]);
                        }
                        j -= 1;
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

        private void InnerDataDelF2(DataTable DT1, String MachineCode)
        {
            try
            {
                string VntSchNo = TxtLocationCode.Text + TxtEntryno.Text + "/" + TxtAccYear.Text;
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData1.Rows[j - 1]["RequestNo"].ToString() == VntSchNo & (DtData1.Rows[j - 1]["ItemCode"].ToString() == MachineCode)))
                        {
                            DtData1.Rows.Remove(DtData1.Rows[j - 1]);
                        }
                        j -= 1;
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

        private void ReasonDataDelF2(DataTable DT2, String MachineCode, String JobCardNo, String RetItemCode)
        {
            try
            {
                string VntSchNo = Convert.ToString(TxtLocationCode.Text) + Convert.ToString(TxtEntryno.Text) + "/" + Convert.ToString(TxtAccYear.Text);
                int j = 0;
                j = DT2.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData2.Rows[j - 1]["ProductionNo"].ToString() == VntSchNo & (DtData2.Rows[j - 1]["MachineCode"].ToString() == MachineCode) & (DtData2.Rows[j - 1]["JobCardNo"].ToString() == JobCardNo) & (DtData2.Rows[j - 1]["RetItemCode"].ToString() == RetItemCode)))
                        {
                            DtData2.Rows.Remove(DtData2.Rows[j - 1]);
                        }
                        j -= 1;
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

        private void ReasonDataDelF2Out(DataTable DT2, String MachineCode)
        {
            try
            {
                string VntSchNo = Convert.ToString(TxtLocationCode.Text) + Convert.ToString(TxtEntryno.Text) + "/" + Convert.ToString(TxtAccYear.Text);
                int j = 0;
                j = DT2.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData2.Rows[j - 1]["RequestNo"].ToString() == VntSchNo & (DtData2.Rows[j - 1]["ItemCode"].ToString() == MachineCode)))
                        {
                            DtData2.Rows.Remove(DtData2.Rows[j - 1]);
                        }
                        j -= 1;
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

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Location":
                        Sw.SWComSearch("ProductionCallsearch", "SHRLOCATION1", "Location", MdlAuto.StrUserName, "", "", "", "", "", "", "", MdlAuto.StrUserName);
                        break;

                    case "Item":
                        Sw.SWComSearch("ProductionCallsearch", "SHRITEM1", "Item", "", "", "", "", "", "", "", "", MdlAuto.StrUserName);
                        break;

                    case "ShearingReq":
                        if (TxtSItemCode.Text != "")
                        {
                            Sw.SWComSearch("ProductionCallsearch", "SHRSHEARINGREQ1", "ShearingReq", MdlAuto.StrAccYear, TxtSItemCode.Text, TxtSLocCode.Text, TxtFrom.Text, TxtTo.Text, "", "", "", MdlAuto.StrUserName);
                        }
                        else
                        {
                            Sw.SWComSearch("ProductionCallsearch", "SHRSHEARINGREQ2", "ShearingReq", MdlAuto.StrAccYear, TxtSLocCode.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "", MdlAuto.StrUserName);
                        }
                        break;

                    //case "Sheet":
                    //    Sw.SWComSearch("ProductionCallsearch", "SHRSHEET1", "Sheet", "", "", "", "", "", "", "", "", MdlAuto.StrUserName);
                    //    break;

                    case "AlterSheet":
                        string matcode = Convert.ToString(GrdMaterial.CurrentRow.Cells[0].Value);
                        if (CmbType.Text == "Manufacturing")
                        {
                            //SW.SWComSearch("select a.ItemCode,a.ItemName,a.StockQuantity,a.Sp7,a.Sp4,a.Sp1,a.CustomerPartNo from (select distinct a.ItemCode,a.ItemName,sum(b.Quantity) StockQuantity,a.Sp7,a.Sp4,a.Sp1,CustomerPartNo from (select distinct ItemCode,ItemName,UOM,Sp7,Sp4,Sp1,CustomerPartNo from Tbl_ItemHd where ItemCode in (Select ItemCode from Tbl_ItemApproval) and MainGroup='RM')a left join Tbl_ItemStock b on a.ItemCode=b.ItemCode group by a.ItemCode,a.ItemName,a.Sp7,a.Sp4,a.Sp1,CustomerPartNo )a where 1=1", "Sheet", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Desc", "a.StockQuantity", "Stock Quantity", "a.Sp7", "Length", "a.Sp4", "Width", "a.Sp1", "Thickness", "a.CustomerPartNo", "Customer Part No", "", 0, "");

                            Sw.SWComSearch("ProductionCallsearch", "SHRSHEET3", "AlterSheet", TxtLocationCode.Text, matcode, "", "", "", "", "", "", MdlAuto.StrUserName);
                        }
                        else
                        {
                            //SW.SWComSearch("select a.ItemCode,a.ItemName,a.StockQuantity,a.Sp7,a.Sp4,a.Sp1,a.CustomerPartNo from (select distinct a.ItemCode,a.ItemName,sum(b.Quantity) StockQuantity,a.Sp7,a.Sp4,a.Sp1,CustomerPartNo from (select distinct ItemCode,ItemName,UOM,Sp7,Sp4,Sp1,CustomerPartNo from Tbl_ItemHd where ItemCode in (Select ItemCode from Tbl_ItemApproval) and MainGroup='RM')a left join Tbl_CustItemStock b on a.ItemCode=b.ItemCode group by a.ItemCode,a.ItemName,a.Sp7,a.Sp4,a.Sp1,CustomerPartNo )a where 1=1", "Sheet", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Desc", "a.StockQuantity", "Stock Quantity", "a.Sp7", "Length", "a.Sp4", "Width", "a.Sp1", "Thickness", "a.CustomerPartNo", "Customer Part No", "", 0, "");
                            Sw.SWComSearch("ProductionCallsearch", "SHRSHEET4", "AlterSheet", matcode, "", "", "", "", "", "", "", MdlAuto.StrUserName);
                        }
                        break;

                    case "Sheet":
                        if (Convert.ToString(GrdMaterial.CurrentRow.Cells[13].Value) == "Component")
                        {
                            if (CmbType.Text == "Manufacturing")
                            {
                                //SW.SWComSearch("select a.ItemCode,a.ItemName,a.StockQuantity,a.Sp7,a.Sp4,a.Sp1,a.CustomerPartNo from (select distinct a.ItemCode,a.ItemName,sum(b.Quantity) StockQuantity,a.Sp7,a.Sp4,a.Sp1,CustomerPartNo from (select distinct ItemCode,ItemName,UOM,Sp7,Sp4,Sp1,CustomerPartNo from Tbl_ItemHd where ItemCode in (Select ItemCode from Tbl_ItemApproval) and MainGroup='RM')a left join Tbl_ItemStock b on a.ItemCode=b.ItemCode group by a.ItemCode,a.ItemName,a.Sp7,a.Sp4,a.Sp1,CustomerPartNo )a where 1=1", "Sheet", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Desc", "a.StockQuantity", "Stock Quantity", "a.Sp7", "Length", "a.Sp4", "Width", "a.Sp1", "Thickness", "a.CustomerPartNo", "Customer Part No", "", 0, "");
                                Sw.SWComSearch("ProductionCallsearch", "SHRSHEET1", "Sheet", TxtLocationCode.Text, "", "", "", "", "", "", "", MdlAuto.StrUserName);
                            }
                            else
                            {
                                //SW.SWComSearch("select a.ItemCode,a.ItemName,a.StockQuantity,a.Sp7,a.Sp4,a.Sp1,a.CustomerPartNo from (select distinct a.ItemCode,a.ItemName,sum(b.Quantity) StockQuantity,a.Sp7,a.Sp4,a.Sp1,CustomerPartNo from (select distinct ItemCode,ItemName,UOM,Sp7,Sp4,Sp1,CustomerPartNo from Tbl_ItemHd where ItemCode in (Select ItemCode from Tbl_ItemApproval) and MainGroup='RM')a left join Tbl_CustItemStock b on a.ItemCode=b.ItemCode group by a.ItemCode,a.ItemName,a.Sp7,a.Sp4,a.Sp1,CustomerPartNo )a where 1=1", "Sheet", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Desc", "a.StockQuantity", "Stock Quantity", "a.Sp7", "Length", "a.Sp4", "Width", "a.Sp1", "Thickness", "a.CustomerPartNo", "Customer Part No", "", 0, "");
                                Sw.SWComSearch("ProductionCallsearch", "SHRSHEET2", "Sheet", "", "", "", "", "", "", "", "", MdlAuto.StrUserName);
                            }
                        }
                        else
                        {
                            if (CmbType.Text == "Manufacturing")
                            {
                                //SW.SWComSearch("select a.ItemCode,a.ItemName,a.StockQuantity,a.Sp7,a.Sp4,a.Sp1,a.CustomerPartNo from (select distinct a.ItemCode,a.ItemName,sum(b.Quantity) StockQuantity,a.Sp7,a.Sp4,a.Sp1,CustomerPartNo from (select distinct ItemCode,ItemName,UOM,Sp7,Sp4,Sp1,CustomerPartNo from Tbl_ItemHd where ItemCode in (Select ItemCode from Tbl_ItemApproval) and MainGroup='RM')a left join Tbl_ItemStock b on a.ItemCode=b.ItemCode group by a.ItemCode,a.ItemName,a.Sp7,a.Sp4,a.Sp1,CustomerPartNo )a where 1=1", "Sheet", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Desc", "a.StockQuantity", "Stock Quantity", "a.Sp7", "Length", "a.Sp4", "Width", "a.Sp1", "Thickness", "a.CustomerPartNo", "Customer Part No", "", 0, "");
                                Sw.SWComSearch("ProductionCallsearch", "SHRSHEET9", "Sheet", TxtLocationCode.Text, "", "", "", "", "", "", "", MdlAuto.StrUserName);
                            }
                            else
                            {
                                //SW.SWComSearch("select a.ItemCode,a.ItemName,a.StockQuantity,a.Sp7,a.Sp4,a.Sp1,a.CustomerPartNo from (select distinct a.ItemCode,a.ItemName,sum(b.Quantity) StockQuantity,a.Sp7,a.Sp4,a.Sp1,CustomerPartNo from (select distinct ItemCode,ItemName,UOM,Sp7,Sp4,Sp1,CustomerPartNo from Tbl_ItemHd where ItemCode in (Select ItemCode from Tbl_ItemApproval) and MainGroup='RM')a left join Tbl_CustItemStock b on a.ItemCode=b.ItemCode group by a.ItemCode,a.ItemName,a.Sp7,a.Sp4,a.Sp1,CustomerPartNo )a where 1=1", "Sheet", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Desc", "a.StockQuantity", "Stock Quantity", "a.Sp7", "Length", "a.Sp4", "Width", "a.Sp1", "Thickness", "a.CustomerPartNo", "Customer Part No", "", 0, "");
                                Sw.SWComSearch("ProductionCallsearch", "SHRSHEET2", "Sheet", "", "", "", "", "", "", "", "", MdlAuto.StrUserName);
                            }
                        }
                        break;


                    case "CustCode":
                        Sw.SWComSearch("ProductionCallsearch", "SHRCUSTCODE1", "CustCode", "", "", "", "", "", "", "", "", MdlAuto.StrUserName);
                        break;

                    case "SLocation":
                        Sw.SWComSearch("ProductionCallsearch", "SHRSLOCATION1", "SLocation", "", "", "", "", "", "", "", "", MdlAuto.StrUserName);
                        break;

                    case "SItem":
                        if (!string.IsNullOrEmpty(TxtSRequestNo.Text))
                        {
                            Sw.SWComSearch("ProductionCallsearch", "SHRSITEM1", "SItem", MdlAuto.StrAccYear, TxtSLocCode.Text, TxtSRequestNo.Text, TxtFrom.Text, TxtTo.Text, "", "", "", MdlAuto.StrUserName);

                        }
                        else
                        {
                            Sw.SWComSearch("ProductionCallsearch", "SHRSITEM2", "SItem", MdlAuto.StrAccYear, TxtSLocCode.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "", MdlAuto.StrUserName);

                        }
                        break;

                    case "ShearingLayout":
                        Sw.SWComSearch("ProductionCallsearch", "ShearingLayout", "ShearingLayout", MdlAuto.StrAccYear, "", "", "", "", "", "", "", MdlAuto.StrUserName);
                        break;

                    case "LayoutNo":
                        Sw.SWComSearch("ProductionCallsearch", "LayoutNoShearing", "LayoutNo", MdlAuto.StrAccYear, Convert.ToString(GrdMaterial.CurrentRow.Cells[0].Value), "", "", "", "", "", "", MdlAuto.StrUserName);
                        break;

                    case "InnerItem":
                         //TxtShearingItemCode.Text = Convert.ToString(GrdMaterial.Rows[GrdMaterial.CurrentRow.Index].Cells[0].Value);
                         String S = SW.SWGet_Name("ItemShape", "Tbl_ItemHD", "ItemCode", Convert.ToString(GrdMaterial.Rows[GrdMaterial.CurrentRow.Index].Cells[0].Value));
                         String S1 = SW.SWGet_Name("Grade", "Tbl_ItemHD", "ItemCode", Convert.ToString(GrdMaterial.Rows[GrdMaterial.CurrentRow.Index].Cells[0].Value));

                         if (MdlAuto.CompanyName != "Good Rich Gasket Pvt.Ltd.")
                         {
                             if (Convert.ToString(GrdIssueItem.CurrentRow.Cells[0].Value) != "Component")
                             {
                                 Sw.SWComSearch("ProductionCallsearch", "ShearingInnerItem", "InnerItem", TxtLocationCode.Text, TxtShearingItemCode.Text, "", "", "", "", "", "", MdlAuto.StrUserName);
                             }
                             else
                             {

                                 Sw.SWComSearch("ProductionCallsearch", "ShearingInnerItem", "InnerItem", TxtLocationCode.Text, TxtShearingItemCode.Text, S, S1, "", "", "", "", MdlAuto.StrUserName);
                             }
                         }
                         else
                         {
                             if (Convert.ToString(GrdIssueItem.CurrentRow.Cells[0].Value) != "Component")
                             {
                                 Sw.SWComSearch("ProductionCallsearch", "ShearingInnerItem", "InnerItem", TxtLocationCode.Text, TxtShearingItemCode.Text, "", "", "", "", "", "", MdlAuto.StrUserName);
                             }
                             else
                             {

                                 Sw.SWComSearch("ProductionCallsearch", "ShearingInnerItemTest", "InnerItem", TxtLocationCode.Text, TxtShearingItemCode.Text, S, S1, "", "", "", "", MdlAuto.StrUserName);
                             }
                         }
                        break;

                    case "InnerItemFG":
                        Sw.SWComSearch("ProductionCallsearch", "ShearingInnerItemFG", "InnerItemFG", MdlAuto.StrAccYear, "", "", "", "", "", "", "", MdlAuto.StrUserName);
                        break;

                    case "InnerPo":
                        Sw.SWComSearch("ProductionCallsearch", "ShearingInnerItemFG", "InnerPo", MdlAuto.StrAccYear, Convert.ToString(GrdMaterial.CurrentRow.Cells[0].Value), "", "", "", "", "", "", MdlAuto.StrUserName);
                        break;

                    case "ScrapCode":
                        if (MdlAuto.CompanyName != "Good Rich Gasket Pvt.Ltd.")
                        {
                            Sw.SWComSearch("ProductionCallsearch", "ShearingScrapCode", "ScrapCode", TxtStandard.Text, txtGrade.Text, TxtThickness.Text, "", "", "", "", "", MdlAuto.StrUserName);
                        }
                        else
                        {
                            Sw.SWComSearch("ProductionCallsearch", "ShearingScrapCode1", "ScrapCode", TxtStandard.Text, txtGrade.Text, "", "", "", "", "", "", MdlAuto.StrUserName);
                        }
                        //SW.SWComSearch("select ItemCode,ItemName,UOM,CustomerPartNo from Tbl_ItemHd where Category='Scrap' and (Standard='" + TxtStandard.Text + "' and Grade='" + txtGrade.Text + "' or Sp1='" + TxtThickness.Text + "') ", "ScrapCode", "ItemCode", "ItemName", this, "Where", "Item Code", "Item Name", "Desc", "UOM", "UOM", "CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", 0, "");
                        break;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        { 
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "Location":
                        TxtLocationCode.Text = FrmViewNew.listvar;
                        TxtLocationName.Text = FrmViewNew.ListSubVar;
                        DtData.Rows.Clear();
                        DtData1.Rows.Clear();
                        DtData2.Rows.Clear();
                        GrdMaterial.Rows.Clear();
                        GrdPart.Rows.Clear();
                        GrdPrd.Rows.Clear();
                        GrdMaterial.Rows[0].Cells[13].Value = "Component";
                        break;

                    case "CustCode":
                        TxtCustCode.Text = FrmViewNew.listvar;
                        TxtCustName.Text = FrmViewNew.ListSubVar;
                        break;

                    case "Item":
                        int RowCount = GrdPrd.RowCount;
                        if ((GrdPrd.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReapted(GrdPrd, FrmViewNew.listvar, 0))
                            {
                                RowCount = GrdPrd.RowCount;
                                GrdPrd.Rows.Add();
                                GrdPrd.Rows[RowCount - 1].Cells[0].Value = FrmViewNew.listvar;
                                GrdPrd.Rows[RowCount - 1].Cells[1].Value = FrmViewNew.ListSubVar;
                                GrdPrd.Rows[RowCount - 1].Cells[2].Value = FrmViewNew.ListSubVar1;
                                GrdPrd.Rows[RowCount - 1].Cells[3].Selected = true;
                                GrdPrd.CurrentCell = GrdPrd.Rows[RowCount - 1].Cells[3];
                            }
                            else
                            {
                                MessageBox.Show("Item Code Already Exists", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReapted(GrdPrd, FrmViewNew.listvar, 0))
                            {
                                GrdPrd.CurrentRow.Cells[0].Value = FrmViewNew.listvar;
                                GrdPrd.CurrentRow.Cells[1].Value = FrmViewNew.ListSubVar;
                                GrdPrd.CurrentRow.Cells[2].Value = FrmViewNew.ListSubVar1;
                                GrdPrd.CurrentRow.Cells[3].Selected = true;
                                GrdPrd.CurrentCell = GrdPrd.CurrentRow.Cells[3];
                            }
                            else
                            {
                                MessageBox.Show("Item Code Already Exists", SW.strCompanyName);
                            }
                        }
                        break;

                    case "ShearingReq":
                        TxtSRequestNo.Text = FrmViewNew.listvar;
                        break;

                    case "LayoutNo":

                        RowCount = GrdMaterial.RowCount;
                        if ((GrdMaterial.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReapted(GrdMaterial, FrmViewNew.listvar, 0))
                            {
                                RowCount = GrdMaterial.RowCount;
                                GrdMaterial.Rows.Add();
                                GrdMaterial.Rows[RowCount - 1].Cells[11].Value = FrmViewNew.listvar;
                                //GrdDespatch.CurrentCell = GrdDespatch.Rows[RowCount - 1].Cells[9];
                            }
                            else
                            {
                                MessageBox.Show("Layout No Already Exists", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReapted(GrdMaterial, FrmViewNew.listvar, 0))
                            {
                                GrdMaterial.CurrentRow.Cells[11].Value = FrmViewNew.listvar; // SW.SWGetTblFld("RetItemCode", "Tbl_FlowProcessDt", "PartCode", sp1, "OpNo", (OpNo - 10).ToString(), "", "");
                                //GrdIssue.CurrentCell = GrdIssue.CurrentRow.Cells[9];
                            }
                            else
                            {
                                MessageBox.Show("Layout No Already Exists", SW.strCompanyName);
                            }
                        }


                        break;
                    //case "Sheet":
                    //    RowCount = GrdMaterial.RowCount;
                    //    if ((GrdMaterial.CurrentCell.RowIndex + 1) == RowCount)
                    //    {
                    //        if (SW.SWGridCheckReapted(GrdMaterial, FrmViewNew.listvar, 0))
                    //        {
                    //            RowCount = GrdMaterial.RowCount;
                    //            GrdMaterial.Rows.Add();
                    //            GrdMaterial.Rows[RowCount - 1].Cells[0].Value = FrmViewNew.listvar;
                    //            GrdMaterial.Rows[RowCount - 1].Cells[1].Value = FrmViewNew.ListSubVar;
                    //            GrdMaterial.Rows[RowCount - 1].Cells[2].Value = FrmViewNew.ListSubVar1;
                    //            if (CmbType.Text == "Manufacturing")
                    //            {
                    //                GrdMaterial.Rows[RowCount - 1].Cells[3].Value = SW.SWGet_SumQtyTwo("Quantity", "Tbl_ItemStock", "ItemCode", FrmViewNew.listvar,"LocationCode",TxtLocationCode.Text);
                    //            }
                    //            else
                    //            {
                    //                GrdMaterial.Rows[RowCount - 1].Cells[3].Value = SW.SWGet_SumQtyThree("Quantity", "tbl_CustItemstock", "CustCode", TxtCustCode.Text, "ItemCode", FrmViewNew.listvar,"LocationCode",TxtLocationCode.Text);
                    //            }
                    //            GrdMaterial.Rows[RowCount - 1].Cells[5].Value = FrmViewNew.ListSubVar2;
                    //            GrdMaterial.Rows[RowCount - 1].Cells[6].Value = FrmViewNew.ListSubVar3;
                    //            GrdMaterial.Rows[RowCount - 1].Cells[7].Value = FrmViewNew.ListSubVar4;
                    //            GrdMaterial.Rows[RowCount - 1].Cells[4].Selected = true;
                    //            GrdMaterial.CurrentCell = GrdMaterial.Rows[RowCount - 1].Cells[4];
                    //        }
                    //        else
                    //        {
                    //            MessageBox.Show("Item Code Already Exists", SW.strCompanyName);
                    //        }
                    //    }
                    //    else
                    //    {
                    //        if (SW.SWGridCheckReapted(GrdMaterial, FrmViewNew.listvar, 0))
                    //        {
                    //            GrdMaterial.CurrentRow.Cells[0].Value = FrmViewNew.listvar;
                    //            GrdMaterial.CurrentRow.Cells[1].Value = FrmViewNew.ListSubVar;
                    //            GrdMaterial.CurrentRow.Cells[2].Value = FrmViewNew.ListSubVar1;
                    //            if (CmbType.Text == "Manufacturing")
                    //            {
                    //                GrdMaterial.CurrentRow.Cells[3].Value = SW.SWGet_SumQtyTwo("Quantity", "Tbl_ItemStock", "ItemCode", FrmViewNew.listvar,"LocationCode",TxtLocationCode.Text);
                    //            }
                    //            else
                    //            {
                    //                GrdMaterial.CurrentRow.Cells[3].Value = SW.SWGet_SumQtyThree("Quantity", "tbl_CustItemstock", "CustCode", TxtCustCode.Text, "ItemCode", FrmViewNew.listvar,"LocationCode",TxtLocationCode.Text);
                    //            }
                    //            GrdMaterial.CurrentRow.Cells[5].Value = FrmViewNew.ListSubVar2;
                    //            GrdMaterial.CurrentRow.Cells[6].Value = FrmViewNew.ListSubVar3;
                    //            GrdMaterial.CurrentRow.Cells[7].Value = FrmViewNew.ListSubVar4;
                    //            GrdMaterial.CurrentRow.Cells[4].Selected = true;
                    //            GrdMaterial.CurrentCell = GrdMaterial.CurrentRow.Cells[4];
                    //        }
                    //        else
                    //        {
                    //            MessageBox.Show("Item Code Already Exists", SW.strCompanyName);
                    //        }
                    //    }
                    //    break;
                    case "Sheet":
                        //RowCount = GrdMaterial.RowCount;
                        //if ((GrdMaterial.CurrentCell.RowIndex + 1) == RowCount)
                        //{
                        //    if (SW.SWGridCheckReapted(GrdMaterial, FrmViewNew.listvar, 0))
                        //    {
                        //        RowCount = GrdMaterial.RowCount;
                        //        GrdMaterial.Rows.Add();
                        //        GrdMaterial.Rows[RowCount - 1].Cells[0].Value = FrmViewNew.listvar;
                        //        GrdMaterial.Rows[RowCount - 1].Cells[1].Value = FrmViewNew.ListSubVar;
                        //        //GrdMaterial.Rows[RowCount - 1].Cells[2].Value = FrmViewNew.ListSubVar1;
                        //        GrdMaterial.Rows[RowCount - 1].Cells[2].Value = SW.SWGet_Name("UOM", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                        //        GrdMaterial.Rows[RowCount - 1].Cells[3].Value = FrmViewNew.ListSubVar1;
                        //        //if (CmbType.Text == "Manufacturing")
                        //        //{
                        //        //    GrdMaterial.Rows[RowCount - 1].Cells[3].Value = SW.SWGet_SumQtyTwo("Quantity", "Tbl_ItemStock", "ItemCode", FrmViewNew.listvar,"LocationCode",TxtLocationCode.Text);
                        //        //}
                        //        //else
                        //        //{
                        //        //    GrdMaterial.Rows[RowCount - 1].Cells[3].Value = SW.SWGet_SumQtyThree("Quantity", "tbl_CustItemstock", "CustCode", TxtCustCode.Text, "ItemCode", FrmViewNew.listvar,"LocationCode",TxtLocationCode.Text);
                        //        //}
                        //        GrdMaterial.Rows[RowCount - 1].Cells[5].Value = FrmViewNew.ListSubVar2;
                        //        GrdMaterial.Rows[RowCount - 1].Cells[6].Value = FrmViewNew.ListSubVar3;
                        //        GrdMaterial.Rows[RowCount - 1].Cells[7].Value = FrmViewNew.ListSubVar4;
                        //         GrdMaterial.Rows[RowCount - 1].Cells[13].Value = "Component";
                        //        GrdMaterial.Rows[RowCount - 1].Cells[4].Selected = true;
                        //        GrdMaterial.CurrentCell = GrdMaterial.Rows[RowCount - 1].Cells[4];
                               
                        //    }
                        //    else
                        //    {
                        //        MessageBox.Show("Item Code Already Exists", SW.strCompanyName);
                        //    }
                        //}
                        //else
                        //{
                        //    if (SW.SWGridCheckReapted(GrdMaterial, FrmViewNew.listvar, 0))
                        //    {
                        //        GrdMaterial.CurrentRow.Cells[0].Value = FrmViewNew.listvar;
                        //        GrdMaterial.CurrentRow.Cells[1].Value = FrmViewNew.ListSubVar;
                        //        //GrdMaterial.CurrentRow.Cells[2].Value = FrmViewNew.ListSubVar1;
                        //        GrdMaterial.CurrentRow.Cells[2].Value = SW.SWGet_Name("UOM", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                        //        //if (CmbType.Text == "Manufacturing")
                        //        //{
                        //        //    GrdMaterial.CurrentRow.Cells[3].Value = SW.SWGet_SumQtyTwo("Quantity", "Tbl_ItemStock", "ItemCode", FrmViewNew.listvar, "LocationCode", TxtLocationCode.Text);
                        //        //}
                        //        //else
                        //        //{
                        //        //    GrdMaterial.CurrentRow.Cells[3].Value = SW.SWGet_SumQtyThree("Quantity", "tbl_CustItemstock", "CustCode", TxtCustCode.Text, "ItemCode", FrmViewNew.listvar, "LocationCode", TxtLocationCode.Text);
                        //        //}
                        //        GrdMaterial.CurrentRow.Cells[3].Value = FrmViewNew.ListSubVar1;
                        //        GrdMaterial.CurrentRow.Cells[5].Value = FrmViewNew.ListSubVar2;
                        //        GrdMaterial.CurrentRow.Cells[6].Value = FrmViewNew.ListSubVar3;
                        //        GrdMaterial.CurrentRow.Cells[7].Value = FrmViewNew.ListSubVar4;
                        //        GrdMaterial.CurrentRow.Cells[4].Selected = true;
                        //        GrdMaterial.CurrentCell = GrdMaterial.CurrentRow.Cells[4];
                        //    }
                        //    else
                        //    {
                        //        MessageBox.Show("Item Code Already Exists", SW.strCompanyName);
                        //    }
                        //}
                        RowCount = GrdMaterial.RowCount;
                        if ((GrdMaterial.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReapted(GrdMaterial, FrmViewNew.listvar, 0))
                            {
                                RowCount = GrdMaterial.RowCount;
                                GrdMaterial.Rows.Add();
                                GrdMaterial.Rows[RowCount - 1].Cells[0].Value = FrmViewNew.listvar;
                                GrdMaterial.Rows[RowCount - 1].Cells[1].Value = FrmViewNew.ListSubVar;
                                //GrdMaterial.Rows[RowCount - 1].Cells[2].Value = FrmViewNew.ListSubVar1;
                                GrdMaterial.Rows[RowCount - 1].Cells[2].Value = SW.SWGet_Name("UOM", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                                GrdMaterial.Rows[RowCount - 1].Cells[3].Value = FrmViewNew.ListSubVar1;
                                //if (CmbType.Text == "Manufacturing")
                                //{
                                //    GrdMaterial.Rows[RowCount - 1].Cells[3].Value = SW.SWGet_SumQtyTwo("Quantity", "Tbl_ItemStock", "ItemCode", FrmViewNew.listvar,"LocationCode",TxtLocationCode.Text);
                                //}
                                //else
                                //{
                                //    GrdMaterial.Rows[RowCount - 1].Cells[3].Value = SW.SWGet_SumQtyThree("Quantity", "tbl_CustItemstock", "CustCode", TxtCustCode.Text, "ItemCode", FrmViewNew.listvar,"LocationCode",TxtLocationCode.Text);
                                //}
                                GrdMaterial.Rows[RowCount - 1].Cells[4].Value = FrmViewNew.ListSubVar2;
                                GrdMaterial.Rows[RowCount - 1].Cells[5].Value = SW.SWGet_Name("Sp7", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                                GrdMaterial.Rows[RowCount - 1].Cells[6].Value = SW.SWGet_Name("Sp4", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                                GrdMaterial.Rows[RowCount - 1].Cells[7].Value = SW.SWGet_Name("Sp1", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                                GrdMaterial.Rows[RowCount - 1].Cells[8].Value = SW.SWGet_Name("WeightQty", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                                GrdMaterial.Rows[RowCount - 1].Cells[11].Value = FrmViewNew.ListSubVar4;
                                GrdMaterial.Rows[RowCount - 1].Cells[13].Value = "Component";
                                GrdMaterial.Rows[RowCount - 1].Cells[15].Value = FrmViewNew.ListSubVar3;
                                GrdMaterial.Rows[RowCount - 1].Cells[4].Selected = true;
                                GrdMaterial.CurrentCell = GrdMaterial.Rows[RowCount - 1].Cells[4];

                                textBox1.Text=FrmViewNew.ListSubVar6;
                                textBox2.Text = FrmViewNew.ListSubVar7;
                               
                            }
                            else
                            {
                                MessageBox.Show("Item Code Already Exists", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReapted(GrdMaterial, FrmViewNew.listvar, 0))
                            {
                                GrdMaterial.CurrentRow.Cells[0].Value = FrmViewNew.listvar;
                                GrdMaterial.CurrentRow.Cells[1].Value = FrmViewNew.ListSubVar;
                                //GrdMaterial.CurrentRow.Cells[2].Value = FrmViewNew.ListSubVar1;
                                GrdMaterial.CurrentRow.Cells[2].Value = SW.SWGet_Name("UOM", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                                //if (CmbType.Text == "Manufacturing")
                                //{
                                //    GrdMaterial.CurrentRow.Cells[3].Value = SW.SWGet_SumQtyTwo("Quantity", "Tbl_ItemStock", "ItemCode", FrmViewNew.listvar, "LocationCode", TxtLocationCode.Text);
                                //}
                                //else
                                //{
                                //    GrdMaterial.CurrentRow.Cells[3].Value = SW.SWGet_SumQtyThree("Quantity", "tbl_CustItemstock", "CustCode", TxtCustCode.Text, "ItemCode", FrmViewNew.listvar, "LocationCode", TxtLocationCode.Text);
                                //}
                                GrdMaterial.CurrentRow.Cells[3].Value = FrmViewNew.ListSubVar1;
                                GrdMaterial.CurrentRow.Cells[4].Value = FrmViewNew.ListSubVar2;
                                GrdMaterial.CurrentRow.Cells[5].Value = SW.SWGet_Name("Sp7", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                                GrdMaterial.CurrentRow.Cells[6].Value = SW.SWGet_Name("Sp4", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                                GrdMaterial.CurrentRow.Cells[7].Value = SW.SWGet_Name("Sp1", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                                GrdMaterial.CurrentRow.Cells[8].Value = SW.SWGet_Name("WeightQty", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                                GrdMaterial.CurrentRow.Cells[11].Value = FrmViewNew.ListSubVar4;
                                GrdMaterial.CurrentRow.Cells[15].Value = FrmViewNew.ListSubVar3;
                                GrdMaterial.CurrentRow.Cells[4].Selected = true;
                                GrdMaterial.CurrentCell = GrdMaterial.CurrentRow.Cells[4];

                                textBox1.Text = FrmViewNew.ListSubVar6;
                                textBox2.Text = FrmViewNew.ListSubVar7;
                            }
                            else
                            {
                                MessageBox.Show("Item Code Already Exists", SW.strCompanyName);
                            }
                        }
                        break;

                    case "AlterSheet":
                        RowCount = GridViewAlternat.RowCount;
                        if ((GridViewAlternat.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReapted(GridViewAlternat, FrmViewNew.listvar, 0))
                            {
                                RowCount = GridViewAlternat.RowCount;
                                GridViewAlternat.Rows.Add();
                                GridViewAlternat.Rows[RowCount - 1].Cells[0].Value = FrmViewNew.listvar;
                                GridViewAlternat.Rows[RowCount - 1].Cells[1].Value = FrmViewNew.ListSubVar;
                                GridViewAlternat.Rows[RowCount - 1].Cells[2].Value = SW.SWGet_Name("UOM", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                                GridViewAlternat.Rows[RowCount - 1].Cells[3].Value = FrmViewNew.ListSubVar1;
                                GridViewAlternat.Rows[RowCount - 1].Cells[5].Value = FrmViewNew.ListSubVar2;
                                GridViewAlternat.Rows[RowCount - 1].Cells[6].Value = FrmViewNew.ListSubVar3;
                                GridViewAlternat.Rows[RowCount - 1].Cells[7].Value = FrmViewNew.ListSubVar4;
                                GridViewAlternat.Rows[RowCount - 1].Cells[4].Selected = true;
                                GridViewAlternat.CurrentCell = GridViewAlternat.Rows[RowCount - 1].Cells[4];
                            }
                            else
                            {
                                MessageBox.Show("Item Code Already Exists", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReapted(GridViewAlternat, FrmViewNew.listvar, 0))
                            {
                                GridViewAlternat.CurrentRow.Cells[0].Value = FrmViewNew.listvar;
                                GridViewAlternat.CurrentRow.Cells[1].Value = FrmViewNew.ListSubVar;
                               
                                GridViewAlternat.CurrentRow.Cells[2].Value = SW.SWGet_Name("UOM", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);

                                GridViewAlternat.CurrentRow.Cells[3].Value = FrmViewNew.ListSubVar1;
                                GridViewAlternat.CurrentRow.Cells[5].Value = FrmViewNew.ListSubVar2;
                                GridViewAlternat.CurrentRow.Cells[6].Value = FrmViewNew.ListSubVar3;
                                GridViewAlternat.CurrentRow.Cells[7].Value = FrmViewNew.ListSubVar4;
                                GridViewAlternat.CurrentRow.Cells[4].Selected = true;
                                GridViewAlternat.CurrentCell = GridViewAlternat.CurrentRow.Cells[4];
                            }
                            else
                            {
                                MessageBox.Show("Item Code Already Exists", SW.strCompanyName);
                            }
                        }
                        break;

                    case "SLocation":
                        TxtSLocCode.Text = FrmViewNew.listvar;
                        TxtSLocName.Text = FrmViewNew.ListSubVar;
                        break;

                    case "SItem":
                        TxtSItemCode.Text = FrmViewNew.listvar;
                        TxtSItemName.Text = FrmViewNew.ListSubVar;
                        break;

                    case "ShearingLayout":
                        TxtReItemcode.Text = FrmViewNew.listvar;
                        TxtReItemName.Text = FrmViewNew.ListSubVar;
                        break;

                    case "ScrapCode":
                        TxtScrapCode.Text = FrmViewNew.listvar;
                        TxtScrapItemName.Text = FrmViewNew.ListSubVar;
                        break;

                    case "InnerItem":
                        int RowCount1 = GrdIssueItem.RowCount;
                        if ((GrdIssueItem.CurrentCell.RowIndex + 1) == RowCount1)
                        {
                            if (SW.SWGridCheckReapted(GrdIssueItem, FrmViewNew.listvar, 1))
                            {
                                string BomPart = SW.SWGet_Name("PartCode", "Tbl_BomHd", "PartCode", FrmViewNew.listvar);
                                if (Convert.ToString(BomPart) != "")
                                {
                                    MessageBox.Show("This item have bom,please update", SW.strCompanyName);
                                    return;
                                }
                                RowCount = GrdIssueItem.RowCount;
                                GrdIssueItem.Rows.Add();
                                GrdIssueItem.Rows[RowCount - 1].Cells["InnerItemCode"].Value = FrmViewNew.listvar;
                                GrdIssueItem.Rows[RowCount - 1].Cells["InnerItemName"].Value = FrmViewNew.ListSubVar;
                                GrdIssueItem.Rows[RowCount - 1].Cells["InnerUom"].Value = SW.SWGet_Name("UOM", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                                GrdIssueItem.Rows[RowCount - 1].Cells["InnerLength"].Value = SW.SWGet_Name("Sp7", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                                GrdIssueItem.Rows[RowCount - 1].Cells["InnerWidth"].Value = SW.SWGet_Name("Sp4", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                                GrdIssueItem.Rows[RowCount - 1].Cells["InnerThickNess"].Value = SW.SWGet_Name("Sp1", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                                //GrdIssueItem.Rows[RowCount - 1].Cells["InnerType"].Value = "Component";
                                GrdIssueItem.Rows[RowCount - 1].Cells["InnerQty"].Value = 0.00;
                                GrdIssueItem.Rows[RowCount - 1].Cells["InnerWeight"].Value = 0.00;
                                GrdIssueItem.Rows[RowCount - 1].Cells["InnerQty"].Selected = true;
                                GrdIssueItem.CurrentCell = GrdIssueItem.Rows[RowCount - 1].Cells["InnerQty"];
                            }
                            else
                            {
                                MessageBox.Show("Item Code Already Exist", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReapted(GrdIssueItem, FrmViewNew.listvar, 1))
                            {
                                string BomPart = SW.SWGet_Name("PartCode", "Tbl_BomHd", "PartCode", FrmViewNew.listvar);
                                if (Convert.ToString(BomPart) != "")
                                {
                                    MessageBox.Show("This item have bom,please update", SW.strCompanyName);
                                    return;
                                }
                                RowCount = GrdIssueItem.RowCount;
                                GrdIssueItem.CurrentRow.Cells["InnerItemCode"].Value = FrmViewNew.listvar;
                                GrdIssueItem.CurrentRow.Cells["InnerItemName"].Value = FrmViewNew.ListSubVar;
                                GrdIssueItem.CurrentRow.Cells["InnerUom"].Value = SW.SWGet_Name("UOM", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                                GrdIssueItem.CurrentRow.Cells["InnerLength"].Value = SW.SWGet_Name("Sp7", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                                GrdIssueItem.CurrentRow.Cells["InnerWidth"].Value = SW.SWGet_Name("Sp4", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                                GrdIssueItem.CurrentRow.Cells["InnerThickNess"].Value = SW.SWGet_Name("Sp1", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                                // GrdIssueItem.CurrentRow.Cells["InnerType"].Value = "Component";
                                GrdIssueItem.CurrentRow.Cells["InnerQty"].Value = 0.00;
                                GrdIssueItem.CurrentRow.Cells["InnerWeight"].Value = 0.00;
                                GrdIssueItem.CurrentRow.Cells["InnerQty"].Selected = true;
                                GrdIssueItem.CurrentCell = GrdIssueItem.CurrentRow.Cells["InnerQty"];
                            }
                            else
                            {
                                MessageBox.Show("Item Code Already Exist", SW.strCompanyName);
                            }
                        }
                        break;
                    case "InnerPo":
                        int RowCount7 = GrdIssueItem.RowCount;
                        if ((GrdIssueItem.CurrentCell.RowIndex + 1) == RowCount7)
                        {
                            RowCount = GrdIssueItem.RowCount;
                            GrdIssueItem.Rows.Add();
                            GrdIssueItem.Rows[RowCount - 1].Cells["InnerPo"].Value = FrmViewNew.listvar;
                        }
                        else
                        {
                            RowCount = GrdIssueItem.RowCount;
                            GrdIssueItem.CurrentRow.Cells["InnerPo"].Value = FrmViewNew.listvar;
                        }
                        break;
                    case "InnerItemFG":
                        int RowCount2 = GrdIssueItem.RowCount;
                        if ((GrdIssueItem.CurrentCell.RowIndex + 1) == RowCount2)
                        {
                            if (SW.SWGridCheckReapted(GrdIssueItem, FrmViewNew.listvar, 1))
                            {
                                //string BomPart = SW.SWGet_Name("PartCode", "Tbl_BomHd", "PartCode", FrmViewNew.listvar);
                                string MainPart = SW.SWGet_Name("Itemcode", "Tbl_FlowProcessDt", "RetItemCode", FrmViewNew.listvar);
                                //if (Convert.ToString(BomPart) != "")
                                //{
                                //    MessageBox.Show("This item have bom,please update", SW.strCompanyName);
                                //    return;
                                //}
                                RowCount = GrdIssueItem.RowCount;
                                GrdIssueItem.Rows.Add();
                                GrdIssueItem.Rows[RowCount - 1].Cells["InnerItemCode"].Value = FrmViewNew.listvar;
                                GrdIssueItem.Rows[RowCount - 1].Cells["InnerItemName"].Value = FrmViewNew.ListSubVar;
                                GrdIssueItem.Rows[RowCount - 1].Cells["InnerUom"].Value = FrmViewNew.ListSubVar1;
                                GrdIssueItem.Rows[RowCount - 1].Cells["InnerLength"].Value = SW.SWGet_Name("Sp7", "Tbl_ItemHd", "ItemCode", MainPart);
                                GrdIssueItem.Rows[RowCount - 1].Cells["InnerWidth"].Value = SW.SWGet_Name("Sp4", "Tbl_ItemHd", "ItemCode", MainPart);
                                GrdIssueItem.Rows[RowCount - 1].Cells["InnerThickNess"].Value = SW.SWGet_Name("Sp1", "Tbl_ItemHd", "ItemCode", MainPart);
                                // GrdIssueItem.Rows[RowCount - 1].Cells["InnerType"].Value = "Component";
                                GrdIssueItem.Rows[RowCount - 1].Cells["InnerQty"].Value = 0.00;
                                GrdIssueItem.Rows[RowCount - 1].Cells["InnerWeight"].Value = 0.00;
                                GrdIssueItem.Rows[RowCount - 1].Cells["InnerQty"].Selected = true;
                                GrdIssueItem.CurrentCell = GrdIssueItem.Rows[RowCount - 1].Cells["InnerQty"];
                            }
                            else
                            {
                                MessageBox.Show("Item Code Already Exist", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReapted(GrdIssueItem, FrmViewNew.listvar, 1))
                            {
                                //string BomPart = SW.SWGet_Name("PartCode", "Tbl_BomHd", "PartCode", FrmViewNew.listvar);
                                //if (Convert.ToString(BomPart) != "")
                                //{
                                //    MessageBox.Show("This item have bom,please update", SW.strCompanyName);
                                //    return;
                                //}
                                string MainPart = SW.SWGet_Name("Itemcode", "Tbl_FlowProcessDt", "RetItemCode", FrmViewNew.listvar);
                                RowCount = GrdIssueItem.RowCount;
                                GrdIssueItem.CurrentRow.Cells["InnerItemCode"].Value = FrmViewNew.listvar;
                                GrdIssueItem.CurrentRow.Cells["InnerItemName"].Value = FrmViewNew.ListSubVar;
                                GrdIssueItem.CurrentRow.Cells["InnerUom"].Value = FrmViewNew.ListSubVar1;
                                GrdIssueItem.CurrentRow.Cells["InnerLength"].Value = SW.SWGet_Name("Sp7", "Tbl_ItemHd", "ItemCode", MainPart);
                                GrdIssueItem.CurrentRow.Cells["InnerWidth"].Value = SW.SWGet_Name("Sp4", "Tbl_ItemHd", "ItemCode", MainPart);
                                GrdIssueItem.CurrentRow.Cells["InnerThickNess"].Value = SW.SWGet_Name("Sp1", "Tbl_ItemHd", "ItemCode", MainPart);
                                // GrdIssueItem.CurrentRow.Cells["InnerType"].Value = "Component";
                                GrdIssueItem.CurrentRow.Cells["InnerQty"].Value = 0.00;
                                GrdIssueItem.CurrentRow.Cells["InnerWeight"].Value = 0.00;
                                GrdIssueItem.CurrentRow.Cells["InnerQty"].Selected = true;
                                GrdIssueItem.CurrentCell = GrdIssueItem.CurrentRow.Cells["InnerQty"];
                            }
                            else
                            {
                                MessageBox.Show("Item Code Already Exist", SW.strCompanyName);
                            }
                        }
                        break;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDtTable(String Type, String ProductionNo)
        {
            try
            {
                Type = "SelectDt";
                DataTable dt = new DataTable();
                dt = BL.ShearingReqSelect(Type, ProductionNo, "", "", "", "", "");
                if (dt.Rows.Count > 0)
                {
                    GrdPrd.Rows.Clear();
                    int i = 0;
                    while (i < dt.Rows.Count)
                    {
                        GrdPrd.Rows.Add();
                        GrdPrd.Rows[i].Cells[0].Value = dt.Rows[i]["ItemCode"].ToString();
                        GrdPrd.Rows[i].Cells[1].Value = dt.Rows[i]["ItemName"].ToString();
                        GrdPrd.Rows[i].Cells[2].Value = dt.Rows[i]["Uom"].ToString();
                        GrdPrd.Rows[i].Cells[3].Value = dt.Rows[i]["Qty"].ToString();
                        i += 1;
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayStock(String Type, String ProductionNo)
        {
            try
            {
                Type = "SelectBlank";
                DataTable dt = new DataTable();
                dt = BL.ShearingReqSelect(Type, ProductionNo, "", "", "", "", "");
                if (dt.Rows.Count > 0)
                {
                    GrdPart.Rows.Clear();
                    int i = 0;
                    while (i < dt.Rows.Count)
                    {
                        GrdPart.Rows.Add();
                        GrdPart.Rows[i].Cells[0].Value = dt.Rows[i]["BlankCode"].ToString();
                        GrdPart.Rows[i].Cells[1].Value = dt.Rows[i]["BlankName"].ToString();
                        GrdPart.Rows[i].Cells[2].Value = dt.Rows[i]["Uom"].ToString();
                        GrdPart.Rows[i].Cells[3].Value = dt.Rows[i]["NeedQty"].ToString();
                        GrdPart.Rows[i].Cells[4].Value = dt.Rows[i]["NeedQtyKgs"].ToString();
                        GrdPart.Rows[i].Cells[5].Value = dt.Rows[i]["StockQty"].ToString();
                        GrdPart.Rows[i].Cells[6].Value = dt.Rows[i]["ProduceQty"].ToString();
                        GrdPart.Rows[i].Cells[7].Value = dt.Rows[i]["ProduceQtyKgs"].ToString();
                        i += 1;
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayItem(String Type, String ProductionNo)
        {
            try
            {
                Type = "SelectRM";
                DataTable dt = new DataTable();
                dt = BL.ShearingReqSelect(Type, ProductionNo, "", "", "", "", "");
                if (dt.Rows.Count > 0)
                {
                    GrdMaterial.Rows.Clear();
                    int i = 0;
                    while (i < dt.Rows.Count)
                    {
                        GrdMaterial.Rows.Add();
                        GrdMaterial.Rows[i].Cells[0].Value = dt.Rows[i]["MatCode"].ToString();
                        GrdMaterial.Rows[i].Cells[1].Value = dt.Rows[i]["MatName"].ToString();
                        GrdMaterial.Rows[i].Cells[2].Value = dt.Rows[i]["Uom"].ToString();
                        GrdMaterial.Rows[i].Cells[3].Value = SW.SWGet_SumQty("Quantity", "Tbl_ItemStock", "ItemCode", dt.Rows[i]["MatCode"].ToString());
                        GrdMaterial.Rows[i].Cells[4].Value = dt.Rows[i]["Qty"].ToString();
                        GrdMaterial.Rows[i].Cells[5].Value = dt.Rows[i]["Length"].ToString();
                        GrdMaterial.Rows[i].Cells[6].Value = dt.Rows[i]["Width"].ToString();
                        GrdMaterial.Rows[i].Cells[7].Value = dt.Rows[i]["Thickness"].ToString();
                        GrdMaterial.Rows[i].Cells[11].Value = dt.Rows[i]["LayoutNo"].ToString();


                        GrdMaterial.Rows[i].Cells[13].Value = dt.Rows[i]["ComponentType"].ToString();
                        if (Convert.ToString(GrdMaterial.Rows[i].Cells[13].Value) != "Cut Bit")
                        {
                            GrdMaterial.Rows[i].Cells[3].Value = SW.SWGet_SumQty("Quantity", "Tbl_ItemStock", "ItemCode", dt.Rows[i]["MatCode"].ToString());
                        }
                        else
                        {
                            GrdMaterial.Rows[i].Cells[3].Value = SW.SWGet_SumQty("Quantity", "Tbl_CutBitStock", "ItemCode", dt.Rows[i]["MatCode"].ToString());
                        }
                        GrdMaterial.Rows[i].Cells[15].Value = dt.Rows[i]["ShearingPlanNo"].ToString();

                        i += 1;
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayHeaderTable(String Type, String ProductionNo)
        {
            try
            {
                DataTable dt = new DataTable();
                dt = BL.ShearingReqSelect("SelectHd", ProductionNo, "", "", "", "", "");
                if (dt.Rows.Count > 0)
                {
                    int i = 0;
                    while (i <= dt.Rows.Count - 1)
                    {
                        TxtLocationCode.Text = Convert.ToString(dt.Rows[i]["LocationCode"]);
                        TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", Convert.ToString(dt.Rows[i]["LocationCode"]));
                        CmbType.Text = Convert.ToString(dt.Rows[i]["Type"]);
                        if (CmbType.Text == "Labour")
                        {
                            LblCustCode.Visible = true;
                            TxtCustCode.Visible = true;
                            TxtCustName.Visible = true;
                            TxtCustCode.Text = Convert.ToString(dt.Rows[i]["CustCode"]);
                            TxtCustName.Text = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", Convert.ToString(dt.Rows[i]["CustCode"]));
                        }
                        if (Convert.ToString(dt.Rows[i]["RequestDate"]) == "")
                        {
                            TxtEntryDt.Text = "";
                        }
                        else
                        {
                            TxtEntryDt.Text = (Convert.ToDateTime(dt.Rows[i]["RequestDate"]).ToString("dd/MM/yyyy"));
                        }
                        i += 1;
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DisplayInnerTable(String SCGrnNo)
        {
            DtData5.Rows.Clear();
            DtData6.Rows.Clear();
            DataTable DS = new DataTable();
            DataTable DS1 = new DataTable();
            DS = BL.ShearingReqSelect("SelectShearingDt", SCGrnNo, MdlAuto.StrAccYear, TxtShearingItemCode.Text, TxtFrom.Text, TxtTo.Text, TxtSLocCode.Text);
            int row = DS.Rows.Count;
            int row1 = DS1.Rows.Count;
            if (row > 0)
            {
                DataRow DRow5 = null;
                for (int i = 0; i < DS.Rows.Count; i++)
                {
                    DRow5 = DtData5.NewRow();

                    DRow5["EntryNo"] = DS.Rows[i]["EntryNo"].ToString();
                    DRow5["ItemCode"] = DS.Rows[i]["ItemCode"].ToString();
                    DRow5["LayoutNo"] = DS.Rows[i]["LayoutNo"].ToString();
                    DRow5["ReceivedQty"] = DS.Rows[i]["ReceivedQty"].ToString();
                    DRow5["MaterialCode"] = DS.Rows[i]["MaterialCode"].ToString();
                    DRow5["MaterialName"] = DS.Rows[i]["MaterialName"].ToString();
                    DRow5["UOM"] = DS.Rows[i]["UOM"].ToString();
                    DRow5["ReqQty"] = DS.Rows[i]["ReqQty"].ToString();
                    DRow5["Length"] = DS.Rows[i]["Length"].ToString();
                    DRow5["Width"] = DS.Rows[i]["Width"].ToString();
                    DRow5["Thickness"] = DS.Rows[i]["Thickness"].ToString();
                    DRow5["Weight"] = DS.Rows[i]["Weight"].ToString();
                    DRow5["StockType"] = DS.Rows[i]["StockType"].ToString();
                    DRow5["PoNo"] = DS.Rows[i]["PoNo"].ToString();
                    DRow5["RowNo"] = DS.Rows[i]["RowNo"].ToString();
                    DRow5["SLNO"] = DS.Rows[i]["SLNO"].ToString();

                    DtData5.Rows.Add(DRow5);
                }

            }
            DS1 = BL.ShearingReqSelect("SelectShearingDt1", SCGrnNo, MdlAuto.StrAccYear, TxtShearingItemCode.Text, TxtFrom.Text, TxtTo.Text, TxtSLocCode.Text);
            row1 = DS1.Rows.Count;
            if (row1 > 0)
            {
                DataRow DRow5 = null;
                for (int i = 0; i < DS1.Rows.Count; i++)
                {
                    DRow5 = DtData6.NewRow();

                    DRow5["EntryNo"] = DS1.Rows[i]["EntryNo"].ToString();
                    DRow5["ItemCode"] = DS1.Rows[i]["ItemCode"].ToString();
                    DRow5["LayoutNo"] = DS1.Rows[i]["LayoutNo"].ToString();
                    DRow5["ScrapItemCode"] = DS1.Rows[i]["ScrapItemCode"].ToString();
                    DRow5["ScrapWeight"] = DS1.Rows[i]["ScrapWeight"].ToString();
                    DRow5["Deviation"] = DS1.Rows[i]["Deviation"].ToString();
                    DRow5["ComponentWeight"] = DS1.Rows[i]["ComponentWeight"].ToString();
                    DRow5["CutBitWeight"] = DS1.Rows[i]["CutBitWeight"].ToString();
                    DRow5["ScrapPer"] = DS1.Rows[i]["ScrapPer"].ToString();
                    DRow5["TotalWeight"] = DS1.Rows[i]["TotalWeight"].ToString();
                    DRow5["PType"] = DS1.Rows[i]["PType"].ToString();
                    DtData6.Rows.Add(DRow5);
                }

            }
            DataTable DS2 = new DataTable();
            DS2 = BL.ShearingReqSelect("SelectShearingDt2", SCGrnNo, MdlAuto.StrAccYear, TxtShearingItemCode.Text, TxtFrom.Text, TxtTo.Text, TxtSLocCode.Text);
             int row2 = DS2.Rows.Count;
             DtData8.Rows.Clear();
             if (row2 > 0)
             {
                 DataRow DRow8 = null;
                 for (int i = 0; i < DS2.Rows.Count; i++)
                 {
                     DRow8 = DtData8.NewRow();

                     DRow8["RequestNo"] = DS2.Rows[i]["RequestNo"].ToString();
                     DRow8["MainItemCode"] = DS2.Rows[i]["MainItemCode"].ToString();
                     DRow8["MatCode"] = DS2.Rows[i]["MatCode"].ToString();
                     DRow8["MatName"] = DS2.Rows[i]["MatName"].ToString();
                     DRow8["Uom"] = DS2.Rows[i]["Uom"].ToString();
                     DRow8["Qty"] = DS2.Rows[i]["Qty"].ToString();
                     DRow8["Length"] = DS2.Rows[i]["Length"].ToString();
                     DRow8["Width"] = DS2.Rows[i]["Width"].ToString();
                     DRow8["Thickness"] = DS2.Rows[i]["Thickness"].ToString();
                     DRow8["Weight"] = DS2.Rows[i]["Weight"].ToString();
                     DRow8["SLNO"] = DS2.Rows[i]["SLNO"].ToString();
                     DRow8["ROWNO"] = DS2.Rows[i]["ROWNO"].ToString();

                     DtData8.Rows.Add(DRow8);
                 }
             }
        }

        private void GrdPart_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdPart, 0, 13);
                }
                SW.SWRowHeaderNo(GrdPart);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdPrd_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdPrd, 0, 13);
                }
                if (GrdPrd.CurrentCell.ColumnIndex == 0)
                {
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ShearingReq");
                        FrmV.Show(this);
                    }
                }
                if (e.KeyCode == Keys.F2)
                {
                    //String MachineCode;
                    //MachineCode = Convert.ToString(GrdPrd.CurrentRow.Cells[0].Value);
                    //InnerDataDelF2(DtData1, MachineCode);
                    //ReasonDataDelF2Out(DtData2, MachineCode);
                    SW.STRowDelete(GrdPrd);
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdPrd.Rows.Insert(GrdPrd.CurrentRow.Index, DataGrid);
                }

                SW.SWRowHeaderNo(GrdPrd);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {
                DataTable DtInsert = new DataTable();
                DataTable DtData6 = new DataTable();
                DataTable DtAllocate6 = new DataTable();

                string com = TxtLocationCode.Text + TxtEntryno.Text + "/" + TxtAccYear.Text;
                DataRow DRow6 = null;
                DtData6.Columns.Add(new DataColumn("RequestNo", typeof(string)));
                DtData6.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData6.Columns.Add(new DataColumn("ItemName", typeof(string)));
                DtData6.Columns.Add(new DataColumn("Uom", typeof(string)));
                DtData6.Columns.Add(new DataColumn("Qty", typeof(string)));
                DtData6.Columns.Add(new DataColumn("SINO", typeof(int)));

                for (int i = 0; i < GrdPrd.RowCount - 1; i++)
                {
                    DRow6 = DtData6.NewRow();
                    DRow6["RequestNo"] = Convert.ToString(com);
                    DRow6["ItemCode"] = Convert.ToString(GrdPrd.Rows[i].Cells[0].Value);
                    DRow6["ItemName"] = Convert.ToString(GrdPrd.Rows[i].Cells[1].Value);
                    DRow6["Uom"] = Convert.ToString(GrdPrd.Rows[i].Cells[2].Value);
                    DRow6["Qty"] = Convert.ToString(GrdPrd.Rows[i].Cells[3].Value);
                    DRow6["SINO"] = Convert.ToInt32(i + 1);
                    DtData6.Rows.Add(DRow6);
                    DtAllocate6 = DtData6;
                }

                //DataRow DRow1 = null;
                //DtData1.Columns.Add(new DataColumn("RequestNo", typeof(string)));
                //DtData1.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                //DtData1.Columns.Add(new DataColumn("BlankCode", typeof(string)));
                //DtData1.Columns.Add(new DataColumn("BlankName", typeof(string)));
                //DtData1.Columns.Add(new DataColumn("Uom", typeof(string)));
                //DtData1.Columns.Add(new DataColumn("NeedQty", typeof(string)));
                //DtData1.Columns.Add(new DataColumn("NeedQtyKgs", typeof(string)));
                //DtData1.Columns.Add(new DataColumn("StockQty", typeof(string)));
                //DtData1.Columns.Add(new DataColumn("ProduceQty", typeof(string)));
                //DtData1.Columns.Add(new DataColumn("ProduceQtyKgs", typeof(string)));
                //DtData1.Columns.Add(new DataColumn("SINO", typeof(int)));

                //for (int i = 0; i < GrdPart.RowCount - 1; i++)
                //{
                //    DRow1 = DtData1.NewRow();
                //    DRow1["RequestNo"] = Convert.ToString(com);
                //    DRow1["ItemCode"] = Convert.ToString(GrdPrd.Rows[i].Cells[0].Value);
                //    DRow1["BlankCode"] = Convert.ToString(GrdPart.Rows[i].Cells[0].Value);
                //    DRow1["BlankName"] = Convert.ToString(GrdPart.Rows[i].Cells[1].Value);
                //    DRow1["Uom"] = Convert.ToString(GrdPart.Rows[i].Cells[2].Value);
                //    DRow1["NeedQty"] = Convert.ToString(GrdPart.Rows[i].Cells[3].Value);
                //    DRow1["NeedQtyKgs"] = Convert.ToString(GrdPart.Rows[i].Cells[4].Value);
                //    DRow1["StockQty"] = Convert.ToString(GrdPart.Rows[i].Cells[5].Value);
                //    DRow1["ProduceQty"] = Convert.ToString(GrdPart.Rows[i].Cells[6].Value);
                //    DRow1["ProduceQtyKgs"] = Convert.ToString(GrdPart.Rows[i].Cells[7].Value);
                //    DRow1["SINO"] = Convert.ToInt32(i + 1);
                //    DtData1.Rows.Add(DRow1);
                //    DtAllocate1 = DtData1;
                //}

                DataTable DS = new DataTable();
                DS = BL.ShearingReqProcess("BtnProcess", DtAllocate6, DtAllocate1);
                int row = DS.Rows.Count;
                if (row > 0)
                {
                    GrdPart.Rows.Clear();
                    for (int i = 0; i < row; i++)
                    {
                        GrdPart.Rows.Add();
                        GrdPart.Rows[i].Cells[0].Value = DS.Rows[i]["BlankCode"].ToString();
                        GrdPart.Rows[i].Cells[1].Value = DS.Rows[i]["BlankName"].ToString();
                        GrdPart.Rows[i].Cells[2].Value = DS.Rows[i]["Uom"].ToString();
                        GrdPart.Rows[i].Cells[3].Value = DS.Rows[i]["NeedQty"].ToString();
                        GrdPart.Rows[i].Cells[4].Value = DS.Rows[i]["NeedQtyKgs"].ToString();
                        GrdPart.Rows[i].Cells[5].Value = DS.Rows[i]["StockQty"].ToString();
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdPrd_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdPrd.CurrentCell.ColumnIndex == 0)
                {
                    lblhelp1.Visible = true;
                }
                if (GrdPrd.RowCount > 1)
                {
                    LblDelRow.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                }
                LblInsRow.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdPrd_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdPrd.RowCount > 1)
                {
                    LblDelRow.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                }
                LblInsRow.Visible = false;
                lblhelp1.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Dtp1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtEntryDt.Text = Convert.ToDateTime(Dtp1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void TxtEntryDt_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtEntryDt_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(lbls2, lbldate, 0);
                lbldate.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEntryDt_Leave(object sender, EventArgs e)
        {
            try
            {
                lbldate.Visible = false;
                if (TxtEntryDt.Text.Length < 10)
                {
                    SW.IsDate(TxtEntryDt.Text);
                    TxtEntryDt.Clear();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEntryno_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAccYear_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAccYear_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdPrd_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdPrd.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ShearingReq");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdPrd_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdPrd);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdPart_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdPart);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdType_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                Blayer BLDel = new Blayer();
               if (Convert.ToString(GrdType.CurrentRow.Cells[0].Value) != "")
               {
                    if (GrdType.CurrentCell.ColumnIndex == 5)
                    {
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        SW.SetFunctionalrights("Production", "Shearing Request");
                        SW.SWFormButtonStatus(this, StrAction);
                        //TxtLocationCode.Text = GrdType.CurrentRow.Cells[7].Value.ToString();
                        //TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                        string Location = GrdType.CurrentRow.Cells[3].Value.ToString();
                        int Length = Location.Length;
                        string sp = (Convert.ToString(GrdType.CurrentRow.Cells[0].Value));
                      
                        string[] sps;
                        sps = sp.Split("/".ToCharArray());
                        // TxtEntryno.Text = sps[0].Substring(sps[0].Length - Length, 7);

                        TxtEntryno.Text = sps[0].Substring(Length);
                        TxtAccYear.Text = sps[1];
                        DisplayHeaderTable("SelectHd", Convert.ToString(GrdType.CurrentRow.Cells[0].Value));
                        DisplayDtTable("SelectDt", Convert.ToString(GrdType.CurrentRow.Cells[0].Value));
                        DisplayItem("SelectRM", Convert.ToString(GrdType.CurrentRow.Cells[0].Value));
                        DisplayStock("SelectBlank", Convert.ToString(GrdType.CurrentRow.Cells[0].Value));
                        DisplayInnerTable(Convert.ToString(GrdType.CurrentRow.Cells[0].Value));
                        TbCtrlProdEnt.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdType.CurrentCell.ColumnIndex == 6)
                    {
                        SW.SetFunctionalrights("Production", "Shearing Request");
                        SW.SWFormButtonStatus(this, "Delete");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        StrAction = "Delete";
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            string sp = (Convert.ToString(GrdType.CurrentRow.Cells[0].Value));
                            string[] sps;
                            sps = sp.Split("/".ToCharArray());
                            TxtEntryno.Text = sps[0].Substring(sps[0].Length - 5, 5);
                            TxtAccYear.Text = sps[1];
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.ShearingReqSelect("Delete", sp, "", "", "", "", "");
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                            }
                            else
                            {
                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                            }
                            DtData.Rows.Clear();
                            DtData1.Rows.Clear();
                            DtData2.Rows.Clear();
                            GrdMaterial.Rows.Clear();
                            GrdPart.Rows.Clear();
                            GrdPrd.Rows.Clear();
                            TxtSRequestNo.Clear();
                            SW.SWCntrlsClear(this);
                            SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                            CodeGen();
                            FillGrid1();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FillGrid()
        {
            try
            {
                //GrdType.Rows.Clear();
                DataTable DTFillGrid = new DataTable();
                DTFillGrid = BL.ShearingReqSelect("FillShow", TxtSRequestNo.Text, MdlAuto.StrAccYear, TxtSItemCode.Text, TxtFrom.Text, TxtTo.Text, TxtSLocCode.Text);
                int row = DTFillGrid.Rows.Count;
                if (row > 0)
                {
                    GrdType.AutoGenerateColumns = false;
                    GrdType.DataSource = DTFillGrid;
                    SW.SWRowHeaderNo(GrdType);
                }
                else
                {
                    GrdType.AutoGenerateColumns = false;
                    GrdType.DataSource = DTFillGrid;
                    GrdType.Refresh();
                }
               /* int i = 0;
                while (i < row)
                {
                    GrdType.Rows.Add();
                    GrdType.Rows[i].Cells[0].Value = DTFillGrid.Rows[i]["RequestNo"].ToString();
                    GrdType.Rows[i].Cells[1].Value = Convert.ToDateTime(DTFillGrid.Rows[i]["RequestDate"]).ToString("dd/MM/yyyy");
                    GrdType.Rows[i].Cells[2].Value = DTFillGrid.Rows[i]["Type"].ToString();
                    GrdType.Rows[i].Cells[3].Value = DTFillGrid.Rows[i]["LocationCode"].ToString();
                    i += 1;
                }*/
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void FillGrid1()
        {
            try
            {
                //GrdType.Rows.Clear();
                DataTable DTFillGrid = new DataTable();
                DTFillGrid = BL.ShearingReqSelect("FillGrid", "", MdlAuto.StrAccYear, "", "", "", "");
                int row = DTFillGrid.Rows.Count;
                if (row > 0)
                {
                    GrdType.AutoGenerateColumns = false;
                    GrdType.DataSource = DTFillGrid;
                    SW.SWRowHeaderNo(GrdType);
                }
                else
                {
                    GrdType.AutoGenerateColumns = false;
                    GrdType.DataSource = DTFillGrid;
                    GrdType.Refresh();
                }
                /*int i = 0;
                while (i < row)
                {
                    GrdType.Rows.Add();
                    GrdType.Rows[i].Cells[0].Value = DTFillGrid.Rows[i]["RequestNo"].ToString();
                    GrdType.Rows[i].Cells[1].Value = Convert.ToDateTime(DTFillGrid.Rows[i]["RequestDate"]).ToString("dd/MM/yyyy");
                    GrdType.Rows[i].Cells[2].Value = DTFillGrid.Rows[i]["Type"].ToString();
                    GrdType.Rows[i].Cells[3].Value = DTFillGrid.Rows[i]["LocationCode"].ToString();
                    i += 1;
                }*/
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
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
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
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
                    StrAction = "Update";
                }
                if (TxtEntryno.Text == "")
                {
                    MessageBox.Show("Request No should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtEntryno.Focus();
                }
                else
                {
                    if (CmbType.Text == "Labour")
                    {
                        TxtCustCode.Tag = "S Customer Code";
                    }
                    else
                    {
                        TxtCustCode.Tag = "O";
                    }
                    if (SW.ValidateForm(this))
                    {
                        if (SW.SWGridValidate(GrdPrd))
                        {
                            if (SW.SWGridValidate(GrdPart))
                            {
                                if (SW.SWGridValidate(GrdMaterial))
                                {
                                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        ChangeRecord(StrAction);
                                    }
                                }
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Production", "Shearing Request");
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    DtData.Rows.Clear();
                    DtData1.Rows.Clear();
                    DtData2.Rows.Clear();
                    DtData5.Rows.Clear();
                    DtData6.Rows.Clear();
                    GrdMaterial.Rows.Clear();
                    GrdPart.Rows.Clear();
                    GrdPrd.Rows.Clear();
                    GrdIssueItem.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    TxtLocationCode.Focus();
                    FillGrid();
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                    LblCustCode.Visible = false;
                    TxtCustCode.Visible = false;
                    TxtCustName.Visible = false;
                    CmbType.Text = "Manufacturing";
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSLocCode.Clear();
                TxtSLocName.Clear();
                TxtSItemCode.Clear();
                TxtSItemName.Clear();
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                TxtSRequestNo.Clear();
                //GrdType.Rows.Clear();
                FillGrid();
                TxtSRequestNo.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdPrd_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    if (GrdPrd.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ShearingReq");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TbCtrlProdEnt_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlProdEnt.SelectedTab.Text == "Edit")
                {
                    DtData.Rows.Clear();
                    DtData1.Rows.Clear();
                    DtData2.Rows.Clear();
                    DtData5.Rows.Clear();
                    DtData6.Rows.Clear();
                    GrdMaterial.Rows.Clear();
                    GrdPart.Rows.Clear();
                    GrdPrd.Rows.Clear();
                    GrdIssueItem.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    SW.SetFunctionalrights("Production", "Shearing Request");
                    StrAction = "Save";
                    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    }
                    FillGrid1();
                    // StrAction = "Cancel";
                    // SW.SWFormButtonStatus(this, "Cancel");
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                    CmbType.Text = "Manufacturing";
                }
                if (StrAction == "Cancel")
                {
                    DtData.Rows.Clear();
                    DtData1.Rows.Clear();
                    DtData2.Rows.Clear();
                    DtData5.Rows.Clear();
                    DtData6.Rows.Clear();
                    GrdMaterial.Rows.Clear();
                    GrdPart.Rows.Clear();
                    GrdPrd.Rows.Clear();
                    GrdIssueItem.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                    LblCustCode.Visible = false;
                    TxtCustCode.Visible = false;
                    TxtCustName.Visible = false;
                    CmbType.Text = "Manufacturing";
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ShearingReq");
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
                SW.VisibleF1Hlp(LblLocCode, lblhelp, 0);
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
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ShearingReq");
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
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ShearingReq");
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
            lblhelp.Visible = false;
            CodeGen();
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            TxtSLocCode.Clear();
            TxtSLocName.Clear();
            TxtSItemCode.Clear();
            TxtSItemName.Clear();
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
            {
                TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
            TxtSRequestNo.Clear();
            //GrdType.Rows.Clear();
            FillGrid1();
        }

        private void FrmShearingRequest_Load(object sender, EventArgs e)
        {
            try
            {
                CodeGen();
                SW.SWGridColor(GrdType);
                SW.SWGridColor(GrdMaterial);
                SW.SWGridColor(GrdPrd);
                SW.SWGridColor(GrdPart);
                SW.SWRowHeaderNo(GrdType);
                SW.SWRowHeaderNo(GrdPrd);
                SW.SWRowHeaderNo(GrdPart);
                SW.SWRowHeaderNo(GrdMaterial);
                label1.Visible = false;
                LblCustCode.Visible = false;
                TxtCustCode.Visible = false;
                TxtCustName.Visible = false;
                CmbType.Text = "Manufacturing";

                SW.SetFunctionalrights("Production", "Shearing Request");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtLocationCode.Focus();
                //FillGrid();
                //TxtFrom.Text = "01/04/" + SW.AccountYear().Substring(0, 4);
                //TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");

                DtData1.Columns.Add(new DataColumn("RequestNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData1.Columns.Add(new DataColumn("BlankCode", typeof(string)));
                DtData1.Columns.Add(new DataColumn("BlankName", typeof(string)));
                DtData1.Columns.Add(new DataColumn("Uom", typeof(string)));
                DtData1.Columns.Add(new DataColumn("NeedQty", typeof(string)));
                DtData1.Columns.Add(new DataColumn("NeedQtyKgs", typeof(string)));
                DtData1.Columns.Add(new DataColumn("StockQty", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ProduceQty", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ProduceQtyKgs", typeof(string)));
                DtData1.Columns.Add(new DataColumn("SINO", typeof(int)));

                DtData2.Columns.Add(new DataColumn("RequestNo", typeof(string)));
                DtData2.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData2.Columns.Add(new DataColumn("BlankCode", typeof(string)));
                DtData2.Columns.Add(new DataColumn("MatCode", typeof(string)));
                DtData2.Columns.Add(new DataColumn("MatName", typeof(string)));
                DtData2.Columns.Add(new DataColumn("Uom", typeof(string)));
                DtData2.Columns.Add(new DataColumn("Qty", typeof(string)));
                DtData2.Columns.Add(new DataColumn("Length", typeof(string)));
                DtData2.Columns.Add(new DataColumn("Width", typeof(string)));
                DtData2.Columns.Add(new DataColumn("Thickness", typeof(string)));
                DtData2.Columns.Add(new DataColumn("LayoutNo", typeof(string)));
                DtData2.Columns.Add(new DataColumn("SINO", typeof(int)));

                DtData5.Columns.Add(new DataColumn("EntryNo", typeof(string)));
                DtData5.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData5.Columns.Add(new DataColumn("LayoutNo", typeof(string)));
                DtData5.Columns.Add(new DataColumn("ReceivedQty", typeof(string)));
                DtData5.Columns.Add(new DataColumn("MaterialCode", typeof(string)));
                DtData5.Columns.Add(new DataColumn("MaterialName", typeof(string)));
                DtData5.Columns.Add(new DataColumn("UOM", typeof(string)));
                DtData5.Columns.Add(new DataColumn("ReqQty", typeof(string)));
                DtData5.Columns.Add(new DataColumn("Length", typeof(string)));
                DtData5.Columns.Add(new DataColumn("Width", typeof(string)));
                DtData5.Columns.Add(new DataColumn("Thickness", typeof(string)));
                DtData5.Columns.Add(new DataColumn("Weight", typeof(string)));
                DtData5.Columns.Add(new DataColumn("StockType", typeof(string)));
                DtData5.Columns.Add(new DataColumn("PoNo", typeof(string)));
                DtData5.Columns.Add(new DataColumn("SLNO", typeof(string)));
                DtData5.Columns.Add(new DataColumn("RowNo", typeof(string)));

                DtData6.Columns.Add(new DataColumn("EntryNo", typeof(string)));
                DtData6.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData6.Columns.Add(new DataColumn("LayoutNo", typeof(string)));
                DtData6.Columns.Add(new DataColumn("ScrapItemCode", typeof(string)));
                DtData6.Columns.Add(new DataColumn("ScrapWeight", typeof(string)));
                DtData6.Columns.Add(new DataColumn("Deviation", typeof(string)));
                DtData6.Columns.Add(new DataColumn("ComponentWeight", typeof(string)));
                DtData6.Columns.Add(new DataColumn("CutBitWeight", typeof(string)));
                DtData6.Columns.Add(new DataColumn("ScrapPer", typeof(string)));
                DtData6.Columns.Add(new DataColumn("TotalWeight", typeof(string)));
                DtData6.Columns.Add(new DataColumn("PType", typeof(string)));

                DtData8.Columns.Add(new DataColumn("RequestNo", typeof(string)));
                DtData8.Columns.Add(new DataColumn("MainItemCode", typeof(string)));
                DtData8.Columns.Add(new DataColumn("MatCode", typeof(string)));
                DtData8.Columns.Add(new DataColumn("MatName", typeof(string)));
                DtData8.Columns.Add(new DataColumn("Uom", typeof(string)));
                DtData8.Columns.Add(new DataColumn("Qty", typeof(string)));
                DtData8.Columns.Add(new DataColumn("Length", typeof(string)));
                DtData8.Columns.Add(new DataColumn("Width", typeof(string)));
                DtData8.Columns.Add(new DataColumn("Thickness", typeof(string)));
                DtData8.Columns.Add(new DataColumn("Weight", typeof(string)));
                DtData8.Columns.Add(new DataColumn("SLNO", typeof(string)));
                DtData8.Columns.Add(new DataColumn("RowNo", typeof(string)));


                DtData72.Columns.Add(new DataColumn("ReqNo", typeof(string)));
                DtData72.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData72.Columns.Add(new DataColumn("CutBitItemCode", typeof(string)));
                DtData72.Columns.Add(new DataColumn("Length", typeof(string)));
                DtData72.Columns.Add(new DataColumn("Width", typeof(string)));
                DtData72.Columns.Add(new DataColumn("StockQty", typeof(string)));
                DtData72.Columns.Add(new DataColumn("ReqQty", typeof(string)));
                DtData72.Columns.Add(new DataColumn("SlNo", typeof(int)));
                DtData72.Columns.Add(new DataColumn("RowNo", typeof(int)));


                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                CodeGen();

                GrdType.AutoGenerateColumns = false;
                
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmShearingRequest_KeyPress(object sender, KeyPressEventArgs e)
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
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmShearingRequest_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Production", "Shearing Request");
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
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnProcess1_Click(object sender, EventArgs e)
        {
            try
            {
                DataTable DtInsert = new DataTable();
                DataTable DtData7 = new DataTable();
                DataTable DtAllocate7 = new DataTable();

                string com = TxtLocationCode.Text + TxtEntryno.Text + "/" + TxtAccYear.Text;
                //DataRow DRow = null;
                //DtData.Columns.Add(new DataColumn("RequestNo", typeof(string)));
                //DtData.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                //DtData.Columns.Add(new DataColumn("ItemName", typeof(string)));
                //DtData.Columns.Add(new DataColumn("Uom", typeof(string)));
                //DtData.Columns.Add(new DataColumn("Qty", typeof(string)));
                //DtData.Columns.Add(new DataColumn("SINO", typeof(int)));

                //for (int i = 0; i < GrdPrd.RowCount - 1; i++)
                //{
                //    DRow = DtData.NewRow();
                //    DRow["RequestNo"] = Convert.ToString(com);
                //    DRow["ItemCode"] = Convert.ToString(GrdPrd.Rows[i].Cells[0].Value);
                //    DRow["ItemName"] = Convert.ToString(GrdPrd.Rows[i].Cells[1].Value);
                //    DRow["Uom"] = Convert.ToString(GrdPrd.Rows[i].Cells[2].Value);
                //    DRow["Qty"] = Convert.ToString(GrdPrd.Rows[i].Cells[3].Value);
                //    DRow["SINO"] = Convert.ToInt32(i + 1);
                //    DtData.Rows.Add(DRow);
                //    DtAllocate = DtData;
                //}

                DataRow DRow7 = null;
                DtData7.Columns.Add(new DataColumn("RequestNo", typeof(string)));
                DtData7.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData7.Columns.Add(new DataColumn("BlankCode", typeof(string)));
                DtData7.Columns.Add(new DataColumn("BlankName", typeof(string)));
                DtData7.Columns.Add(new DataColumn("Uom", typeof(string)));
                DtData7.Columns.Add(new DataColumn("NeedQty", typeof(string)));
                DtData7.Columns.Add(new DataColumn("NeedQtyKgs", typeof(string)));
                DtData7.Columns.Add(new DataColumn("StockQty", typeof(string)));
                DtData7.Columns.Add(new DataColumn("ProduceQty", typeof(string)));
                DtData7.Columns.Add(new DataColumn("ProduceQtyKgs", typeof(string)));
                DtData7.Columns.Add(new DataColumn("SINO", typeof(int)));

                for (int i = 0; i < GrdPart.RowCount - 1; i++)
                {
                    DRow7 = DtData7.NewRow();
                    DRow7["RequestNo"] = Convert.ToString(com);
                    DRow7["ItemCode"] = Convert.ToString(GrdPrd.Rows[i].Cells[0].Value);
                    DRow7["BlankCode"] = Convert.ToString(GrdPart.Rows[i].Cells[0].Value);
                    DRow7["BlankName"] = Convert.ToString(GrdPart.Rows[i].Cells[1].Value);
                    DRow7["Uom"] = Convert.ToString(GrdPart.Rows[i].Cells[2].Value);
                    DRow7["NeedQty"] = Convert.ToString(GrdPart.Rows[i].Cells[3].Value);
                    DRow7["NeedQtyKgs"] = Convert.ToString(GrdPart.Rows[i].Cells[4].Value);
                    DRow7["StockQty"] = Convert.ToString(GrdPart.Rows[i].Cells[5].Value);
                    DRow7["ProduceQty"] = Convert.ToString(GrdPart.Rows[i].Cells[6].Value);
                    DRow7["ProduceQtyKgs"] = Convert.ToString(GrdPart.Rows[i].Cells[7].Value);
                    DRow7["SINO"] = Convert.ToInt32(i + 1);
                    DtData7.Rows.Add(DRow7);
                    DtAllocate7 = DtData7;
                }

                DataTable DS = new DataTable();
                DS = BL.ShearingReqProcess("BtnProcess1", DtAllocate, DtAllocate7);
                int row = DS.Rows.Count;
                if (row > 0)
                {
                    GrdMaterial.Rows.Clear();
                    for (int i = 0; i < row; i++)
                    {
                        GrdMaterial.Rows.Add();
                        GrdMaterial.Rows[i].Cells[0].Value = DS.Rows[i]["MatCode"].ToString();
                        GrdMaterial.Rows[i].Cells[1].Value = DS.Rows[i]["MatName"].ToString();
                        GrdMaterial.Rows[i].Cells[2].Value = DS.Rows[i]["Uom"].ToString();
                        GrdMaterial.Rows[i].Cells[4].Value = DS.Rows[i]["Qty"].ToString();
                        GrdMaterial.Rows[i].Cells[5].Value = DS.Rows[i]["Length"].ToString();
                        GrdMaterial.Rows[i].Cells[6].Value = DS.Rows[i]["Width"].ToString();
                        GrdMaterial.Rows[i].Cells[7].Value = DS.Rows[i]["Thickness"].ToString();
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdPart_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                string ItemCode = Convert.ToString(GrdPart.CurrentRow.Cells[0].Value);
                string PartCode = SW.SWGetTblFld("PartCode", "Tbl_BOMDt", "MaterialCode", ItemCode, "", "", "", "");
                double Qty = Convert.ToDouble(GrdPart.CurrentRow.Cells[6].Value);
                double Weight = Convert.ToDouble(SW.SWGetTblFld("BlankWeight", "Tbl_BOMDt", "PartCode", PartCode, "MaterialCode", ItemCode, "", ""));
                double ProduceQtyKgs = Qty * Weight;
                GrdPart.CurrentRow.Cells[7].Value = ProduceQtyKgs;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdPart_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                string ItemCode = Convert.ToString(GrdPart.CurrentRow.Cells[0].Value);
                string PartCode = SW.SWGetTblFld("PartCode", "Tbl_BOMDt", "MaterialCode", ItemCode, "", "", "", "");
                double Qty = Convert.ToDouble(GrdPart.CurrentRow.Cells[6].Value);
                double Weight = Convert.ToDouble(SW.SWGetTblFld("BlankWeight", "Tbl_BOMDt", "PartCode", PartCode, "MaterialCode", ItemCode, "", ""));
                double ProduceQtyKgs = Qty * Weight;
                GrdPart.CurrentRow.Cells[7].Value = ProduceQtyKgs;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdMaterial_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdMaterial.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("Sheet");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ShearingReq");
                    FrmV.Show(this);
                }
                if (GrdMaterial.CurrentCell.ColumnIndex == 11)
                {
                    //if (TxtSCPoNo.Text != "")
                    //{
                    Callsearch("LayoutNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ShearingReq");
                    FrmV.Show(this);
                    //}
                    //else
                    //{
                    //    MessageBox.Show("Please select Purchase Order", SW.strCompanyName);
                    //    return;
                    //}

                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdMaterial_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdMaterial.CurrentCell.ColumnIndex == 0)
                {
                    lblhelp1.Visible = true;
                }
                if (GrdMaterial.RowCount > 1)
                {
                    LblDelRow.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                }
                LblInsRow.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdMaterial_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdMaterial.RowCount > 1)
                {
                    LblDelRow.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                }
                LblInsRow.Visible = false;
                lblhelp1.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdMaterial_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdMaterial, 0, 13);
                }
                if (GrdMaterial.CurrentCell.ColumnIndex == 0)
                {
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Sheet");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ShearingReq");
                        FrmV.Show(this);
                    }
                }
                if (GrdMaterial.CurrentCell.ColumnIndex == 11)
                {
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("LayoutNo");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ShearingReq");
                        FrmV.Show(this);
                    }
                }
                if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdMaterial);
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdMaterial.Rows.Insert(GrdMaterial.CurrentRow.Index, DataGrid);
                }
                if (e.KeyCode == Keys.F2)
                {
                    if (GrdMaterial.RowCount > 1)
                    {
                        if (MessageBox.Show("Do you want to Delete the Row?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {

                            String JobCardNo, PartCode, RetItemCode, LayoutNo;
                            JobCardNo = Convert.ToString(GrdMaterial.CurrentRow.Cells["JobcardNo"].Value);
                            PartCode = Convert.ToString(GrdMaterial.CurrentRow.Cells["ItemCode"].Value);
                            RetItemCode = Convert.ToString(GrdMaterial.CurrentRow.Cells["ItemCode"].Value);
                            LayoutNo = Convert.ToString(GrdMaterial.CurrentRow.Cells["LayoutNo"].Value);
                            SW.STRowDeleteNew(GrdMaterial);
                            InnerDataDelF2Outer(DtData1, JobCardNo, PartCode);
                            InnerDataDelF2Outer(DtData2, JobCardNo, PartCode);
                            InnerDataDelF25(DtData5, JobCardNo, RetItemCode, LayoutNo);
                            InnerDataDelF26(DtData6, JobCardNo, RetItemCode, LayoutNo);
                        }
                    }
                }

                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdMaterial.Rows.Insert(GrdMaterial.CurrentRow.Index, DataGrid);
                }

                SW.SWRowHeaderNo(GrdMaterial);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void InnerDataDelF2Outer(DataTable DT1, String JobCardNo, String PartCode)
        {
            try
            {
                String VntDesMemoNo = Convert.ToString(TxtLocationCode.Text + TxtEntryno.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;

                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if (DT1 == DtData1)
                        {
                            if ((DtData1.Rows[j - 1][0].ToString() == VntDesMemoNo & (DtData1.Rows[j - 1][1].ToString() == JobCardNo)) && (DtData1.Rows[j - 1][0].ToString() == VntDesMemoNo & (DtData1.Rows[j - 1][2].ToString() == PartCode)))
                            {
                                DtData1.Rows.Remove(DtData1.Rows[j - 1]);
                            }
                        }
                        else if (DT1 == DtData2)
                        {
                            if ((DtData2.Rows[j - 1][0].ToString() == VntDesMemoNo & (DtData2.Rows[j - 1][1].ToString() == JobCardNo)) && (DtData2.Rows[j - 1][0].ToString() == VntDesMemoNo & (DtData2.Rows[j - 1][2].ToString() == PartCode)))
                            {
                                DtData2.Rows.Remove(DtData2.Rows[j - 1]);
                            }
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

        private void InnerDataDelF25(DataTable DT1, String JobCardNo, String PartCode, string LayoutNo)
        {
            try
            {
                String VntIssueNo = Convert.ToString(TxtLocationCode.Text + TxtEntryno.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData5.Rows[j - 1][0].ToString() == VntIssueNo) && (DtData5.Rows[j - 1][1].ToString() == PartCode) && (DtData5.Rows[j - 1]["LayoutNo"].ToString() == LayoutNo))
                        {
                            DtData5.Rows.Remove(DtData5.Rows[j - 1]);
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

        private void InnerDataDelF26(DataTable DT1, String JobCardNo, String PartCode, String LayoutNo)
        {
            try
            {
                String VntIssueNo = Convert.ToString(TxtLocationCode.Text + TxtEntryno.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData6.Rows[j - 1][0].ToString() == VntIssueNo) && (DtData6.Rows[j - 1][1].ToString() == PartCode) && (DtData6.Rows[j - 1]["LayoutNo"].ToString() == LayoutNo))
                        {
                            DtData6.Rows.Remove(DtData6.Rows[j - 1]);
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

        private void GrdMaterial_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    if (GrdMaterial.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("Sheet");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ShearingReq");
                        FrmV.Show(this);
                    }
                    if (GrdMaterial.CurrentCell.ColumnIndex ==11)
                    {
                        Callsearch("LayoutNo");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ShearingReq");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdMaterial_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdMaterial);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdMaterial_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdMaterial);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void WeightCal()
        {
            double weight = 0.00, IssQty = 0.00, Area = 0.00;
            string uom;
            if (Convert.ToString(GrdMaterial.CurrentRow.Cells[0].Value) != "")
            {
                weight = Convert.ToDouble(SW.SWGet_Name("WeightQty", "Tbl_ItemHd", "ItemCode", GrdMaterial.CurrentRow.Cells[0].Value.ToString()));
                uom = Convert.ToString(SW.SWGet_Name("uom", "Tbl_ItemHd", "ItemCode", GrdMaterial.CurrentRow.Cells[0].Value.ToString()));
                if (Convert.ToString(GrdMaterial.CurrentRow.Cells[4].Value) == "")
                {
                    GrdMaterial.CurrentRow.Cells[4].Value = "0.00";
                }
                IssQty = Convert.ToDouble(GrdMaterial.CurrentRow.Cells[4].Value);
                //Area = ((Length * Width * Thickness * Density)/1000000) * IssQty;
                Area = weight * IssQty;
                 GrdMaterial.CurrentRow.Cells[8].Value = "0.00";
                 GrdMaterial.CurrentRow.Cells[8].Value = Area;
                 if ((uom.ToUpper() == "KG") || (uom.ToUpper()== "KGS")) 
                GrdMaterial.CurrentRow.Cells[8].Value = IssQty;
                
            }

        }
        private void AlterWeightCal()
        {
            double weight = 0.00, IssQty = 0.00, Area = 0.00,totweigh=0.00;
            string uom;
            if (Convert.ToString(GridViewAlternat.CurrentRow.Cells[0].Value) != "")
            {
                weight = Convert.ToDouble(SW.SWGet_Name("WeightQty", "Tbl_ItemHd", "ItemCode", GridViewAlternat.CurrentRow.Cells[0].Value.ToString()));
                uom = Convert.ToString(SW.SWGet_Name("uom", "Tbl_ItemHd", "ItemCode", GridViewAlternat.CurrentRow.Cells[0].Value.ToString()));
                if (Convert.ToString(GridViewAlternat.CurrentRow.Cells[4].Value) == "")
                {
                    GridViewAlternat.CurrentRow.Cells[4].Value = "0.00";
                }
                IssQty = Convert.ToDouble(GridViewAlternat.CurrentRow.Cells[4].Value);
                //Area = ((Length * Width * Thickness * Density)/1000000) * IssQty;
                Area = weight * IssQty;
                GridViewAlternat.CurrentRow.Cells[8].Value = Area;
                if ((uom.ToUpper() == "KG") || (uom.ToUpper()== "KGS"))
                GridViewAlternat.CurrentRow.Cells[8].Value = IssQty;
               
                totweigh = totweigh + weight;
                txttotalweight.Text = totweigh.ToString(); 
            }
           

        }
        private void GrdMaterial_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdMaterial.CurrentCell.ColumnIndex == 4)
            {
                WeightCal();
            }
        }

        private void TxtSRequestNo_TextChanged(object sender, EventArgs e)
        {
            //try
            //{
            //    if (TxtSRequestNo.Text != "")
            //    {
            //        GrdType.Rows.Clear();
            //        DataTable DTFillGrid = new DataTable();
            //        DTFillGrid = BL.ShearingReqSelect("TxtChanged", TxtSRequestNo.Text, "");
            //        int row = DTFillGrid.Rows.Count;
            //        int i = 0;
            //        while (i < row)
            //        {
            //            GrdType.Rows.Add();
            //            GrdType.Rows[i].Cells[0].Value = DTFillGrid.Rows[i]["RequestNo"].ToString();
            //            GrdType.Rows[i].Cells[1].Value = Convert.ToDateTime(DTFillGrid.Rows[i]["RequestDate"]).ToString("dd/MM/yyyy");
            //            GrdType.Rows[i].Cells[2].Value = DTFillGrid.Rows[i]["Type"].ToString();
            //            i += 1;
            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = strace.GetFrame(0);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtSRequestNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (!String.IsNullOrEmpty(TxtSLocCode.Text))
                {
                    Callsearch("ShearingReq");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ShearingReq");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSRequestNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (!String.IsNullOrEmpty(TxtSLocCode.Text))
                    {
                        Callsearch("ShearingReq");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ShearingReq");
                        FrmV.Show(this);
                    }
                    else
                    {
                        MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                        return;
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

        private void TxtSRequestNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (!String.IsNullOrEmpty(TxtSLocCode.Text))
                    {
                        Callsearch("ShearingReq");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ShearingReq");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    else
                    {
                        MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                        return;
                    }
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSRequestNo_Enter(object sender, EventArgs e)
        {
            label10.Visible = true;
        }

        private void TxtSRequestNo_Leave(object sender, EventArgs e)
        {
            label10.Visible = false;
        }

        private void CmbType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbType.Text == "Labour")
            {
                LblCustCode.Visible = true;
                TxtCustCode.Visible = true;
                TxtCustName.Visible = true;
            }
            else
            {
                LblCustCode.Visible = false;
                TxtCustCode.Visible = false;
                TxtCustName.Visible = false;
            }
        }

        private void TxtCustCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit" || BtnSubmit.Text == "&Update")
                {
                    Callsearch("CustCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ShearingReq");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustCode_Enter(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit" || BtnSubmit.Text == "&Update")
            {
                SW.VisibleF1Hlp(label1, label3, 0);
                label1.Visible = true;
            }
        }

        private void TxtCustCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit" || BtnSubmit.Text == "&Update")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("CustCode");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ShearingReq");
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

        private void TxtCustCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit" || BtnSubmit.Text == "&Update")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("CustCode");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ShearingReq");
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

        private void TxtCustCode_Leave(object sender, EventArgs e)
        {
            label3.Visible = false;
            label1.Visible = false;
        }

        private void GrdType_Sorted(object sender, EventArgs e)
        {
            SW.SWRowHeaderNo(GrdType);
        }

        private void TxtSLocCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SLocation");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ShearingReq");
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
                label4.Visible = true;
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ShearingReq");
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ShearingReq");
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
            label4.Visible = false;
        }

        private void TxtSItemName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (!String.IsNullOrEmpty(TxtSLocCode.Text))
                {
                    Callsearch("SItem");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ShearingReq");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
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

        private void TxtSItemName_Enter(object sender, EventArgs e)
        {
            try
            {
                label6.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSItemName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (!String.IsNullOrEmpty(TxtSLocCode.Text))
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SItem");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ShearingReq");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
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

        private void TxtSItemName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (!String.IsNullOrEmpty(TxtSLocCode.Text))
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("SItem");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ShearingReq");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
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

        private void TxtSItemName_Leave(object sender, EventArgs e)
        {
            label6.Visible = false;
        }

        private void TxtFrom_Enter(object sender, EventArgs e)
        {
            try
            {
                LblSDate.Visible = false;
                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                            {
                                TxtFrom.Text = "";
                                TxtFrom.Focus();
                            }
                        }
                    }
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

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtFrom);
                        e.Handled = true;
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
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFrom_Leave(object sender, EventArgs e)
        {
            try
            {
                LblSDate.Visible = false;
                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                            {
                                TxtFrom.Text = "";
                                TxtFrom.Focus();
                            }
                        }
                    }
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

        private void TxtTo_Enter(object sender, EventArgs e)
        {
            try
            {
                LblSDate.Visible = false;
                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                            {
                                TxtFrom.Text = "";
                                TxtFrom.Focus();
                            }
                        }
                    }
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

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtTo);
                        e.Handled = true;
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
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTo_Leave(object sender, EventArgs e)
        {
            try
            {
                LblSDate.Visible = false;
                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                            {
                                TxtFrom.Text = "";
                                TxtFrom.Focus();
                            }
                        }
                    }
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

        private void DTP5_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtFrom.Text != "")
                {
                    if (TxtTo.Text != "")
                    {
                        if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                        {
                            TxtFrom.Text = "";
                            TxtFrom.Focus();
                        }
                    }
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

        private void DTP5_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtFrom.Text = Convert.ToDateTime(DTP5.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP6_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtTo.Text != "")
                {
                    if (TxtFrom.Text != "")
                    {
                        if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text), "From Date") == false)
                        {
                            TxtTo.Text = "";
                            TxtTo.Focus();
                        }
                    }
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

        private void DTP6_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtTo.Text = Convert.ToDateTime(DTP6.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void button2_Click(object sender, EventArgs e)
        {
            if (TxtSLocCode.Text != "")
            {
                FillGrid();
            }

            else
            {
                MessageBox.Show("Location should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
        }

        private void TxtReItemName_DoubleClick(object sender, EventArgs e)
        {

        }

        private void TxtReItemName_KeyDown(object sender, KeyEventArgs e)
        {

        }

        private void TxtReItemName_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void TxtReItemcode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ShearingLayout");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ShearingReq");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtReItemcode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("ShearingLayout");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ShearingReq");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtReItemcode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ShearingLayout");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ShearingReq");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void button3_Click(object sender, EventArgs e)
        {
            try
            {
                if (TxtReItemcode.Text != "")
                {
                    GrdMaterial.Rows.Clear();
                    DataTable Dt = new DataTable();
                    Dt = BL.ShearingReqSelect("FillShow1", TxtReItemcode.Text, MdlAuto.StrAccYear, "", "", "", "");
                    if (Dt.Rows.Count > 0)
                    {
                        GrdMaterial.Rows.Clear();
                        for (int i = 0; i < Dt.Rows.Count; i++)
                        {
                            GrdMaterial.Rows.Add();
                            GrdMaterial.Rows[i].Cells[0].Value = Dt.Rows[i]["ItemCode"].ToString();
                            GrdMaterial.Rows[i].Cells[1].Value = Dt.Rows[i]["ItemName"].ToString();
                            GrdMaterial.Rows[i].Cells[2].Value = Dt.Rows[i]["UOM"].ToString();
                            string a = SW.SWGet_Name("Quantity", "Tbl_ItemStock", "ItemCode", Dt.Rows[i]["ItemCode"].ToString());
                            if (a == "")
                            {
                                GrdMaterial.Rows[i].Cells[3].Value = 0.00;
                            }
                            else
                            {
                                GrdMaterial.Rows[i].Cells[3].Value = a;
                            }
                            GrdMaterial.Rows[i].Cells[4].Value = TxtLayoutQty.Text;
                            GrdMaterial.Rows[i].Cells[5].Value = Dt.Rows[i]["ItemLength"].ToString();
                            GrdMaterial.Rows[i].Cells[6].Value = Dt.Rows[i]["ItemWidth"].ToString();
                            GrdMaterial.Rows[i].Cells[7].Value = Dt.Rows[i]["ItemThickness"].ToString();
                            GrdMaterial.Rows[i].Cells[8].Value = Dt.Rows[i]["Weight"].ToString();



                        }
                    }
                }
                else
                {
                    MessageBox.Show("Please choose Shearing Layout No");
                    return;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }

        private void TxtLayoutQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtLayoutQty.Text, e);
        }

        private void Add_Click(object sender, EventArgs e)
        {

        }
        private void FillCutBitInnerGrid(DataTable DataTab, String st)
        {
            try
            {
                if (Convert.ToString(GrdMaterial.Rows[GrdMaterial.CurrentRow.Index].Cells[0].Value) != String.Empty)
                {

                    String str = null;
                    str = DataTab.ToString();
                    if (st == "DtData72")
                    {
                        GrdCutBit.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;

                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData72.Rows[inti]["ItemCode"].ToString() == TxtCutBitItemCode.Text))
                            {
                                GrdCutBit.Rows.Add();
                                GrdCutBit.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["CutBitItemCode"].ToString();
                                GrdCutBit.Rows[intr].Cells[1].Value = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DataTab.Rows[inti]["CutBitItemCode"].ToString());
                                GrdCutBit.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["Length"].ToString();
                                GrdCutBit.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["Width"].ToString();
                                GrdCutBit.Rows[intr].Cells[4].Value = DataTab.Rows[inti]["StockQty"].ToString();
                                GrdCutBit.Rows[intr].Cells[5].Value = DataTab.Rows[inti]["ReqQty"].ToString();
                                intr += 1;



                            }
                        }
                        SW.SWRowHeaderNo(GrdCutBit);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdMaterial_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdMaterial.CurrentCell.ColumnIndex == 12)
            {
                if (Convert.ToString(GrdMaterial.CurrentRow.Cells[11].Value) != "")
                {
                    groupBox1.Visible = false;
                    GrpRawMaterial.Visible = false;
                    groupBox3.Visible = false;
                    GrbShearing.Visible = true;
                    GrpProduct.Visible = false;
                    GrpBlank.Visible = false;
                   

                    alternativegroupbox.Visible = false;
                    GrbShearing.Visible = true;


                    groupBox1.SendToBack();
                    GrpRawMaterial.SendToBack();
                    groupBox3.SendToBack();
                    GrbShearing.SendToBack();
                    GrpProduct.SendToBack();
                    GrpBlank.SendToBack();
                    GrbShearing.SendToBack();


                    GrbShearing.BringToFront();
                    GrbShearing.Focus();


                    TxtShearingItemName.Text = Convert.ToString(GrdMaterial.Rows[GrdMaterial.CurrentRow.Index].Cells[1].Value);
                    TxtShearingItemCode.Text = Convert.ToString(GrdMaterial.Rows[GrdMaterial.CurrentRow.Index].Cells[0].Value);
                    String S = SW.SWGet_Name("ItemShape", "Tbl_ItemHD", "ItemCode", TxtShearingItemCode.Text);
                    String S1 = SW.SWGet_Name("Grade", "Tbl_ItemHD", "ItemCode", TxtShearingItemCode.Text);
                    TxtLayOutNo.Text = Convert.ToString(GrdMaterial.Rows[GrdMaterial.CurrentRow.Index].Cells[11].Value);
                    TxtshearWeight.Text = Convert.ToString(GrdMaterial.Rows[GrdMaterial.CurrentRow.Index].Cells[8].Value);
                    txtLength.Text = (Convert.ToString(GrdMaterial.CurrentRow.Cells[5].Value));
                    TxtWidth.Text = (Convert.ToString(GrdMaterial.CurrentRow.Cells[6].Value));
                    TxtThickness.Text = (Convert.ToString(GrdMaterial.CurrentRow.Cells[7].Value));

                    TxtStandard.Text = SW.SWGet_Name("Standard", "Tbl_ItemHd", "ItemCode", TxtShearingItemCode.Text);
                    txtGrade.Text = SW.SWGet_Name("Grade", "Tbl_ItemHd", "ItemCode", TxtShearingItemCode.Text);
                    txtStdname.Text = SW.SWGet_Name("StandardName", "Tbl_StandardMaster", "StandardCode", TxtStandard.Text);
                    txtGradename.Text = SW.SWGet_Name("GradeName", "Tbl_GradeMaster", "GradeCode", txtGrade.Text);

                    String RecQty = Convert.ToString(GrdMaterial.CurrentRow.Cells[4].Value);
                    //String PndQty = Convert.ToString(GrdDespatch.CurrentRow.Cells["Qty"].Value);
                    double Norms = 0.0000;

                    GrdIssueItem.Rows.Clear();
                    TxtComPonent.Clear();
                    TxtTotalWeightShearing.Text = "0.00";
                    TxtCutBit.Clear();
                    Txtscrap.Clear();
                    Txtscrapper.Clear();

                    InnerDataCheck(DtData6, "DtData6");
                    if (DtData6.Rows.Count >= 1 && Flag == false)
                    {
                        FillInnerGrid5(DtData6, "DtData6");
                        Flag = true;
                        WeightTotal();
                    }
                    InnerDataCheck(DtData5, "DtData1");
                    if (DtData5.Rows.Count >= 1 && Flag == false)
                    {
                        FillInnerGrid5(DtData5, "DtData5");
                        Flag = true;
                        WeightTotal();
                        return;
                    }
                }
            }
            else if (GrdMaterial.CurrentCell.ColumnIndex == 9)
            {
                if (Convert.ToString(GrdMaterial.CurrentRow.Cells[8].Value) != "")
                {
                    groupBox1.Visible = false;
                    GrpRawMaterial.Visible = false;
                    groupBox3.Visible = false;
                    GrbShearing.Visible = true;
                    GrpProduct.Visible = false;
                    GrpBlank.Visible = false;
                    GrbShearing.Visible = false;
                    alternativegroupbox.Visible = true ;                  
                    txtalternativemainitem.Text = Convert.ToString(GrdMaterial.Rows[GrdMaterial.CurrentRow.Index].Cells[0].Value);
                    txtalternativemainitemname.Text = Convert.ToString(GrdMaterial.Rows[GrdMaterial.CurrentRow.Index].Cells[1].Value);
                   
                        FillInnerGrid(DtData8,"DtData8");
                     

                }
            }
            // newly added HEMADEVI A
            else if (GrdMaterial.CurrentCell.ColumnIndex == 14)
            {
                string Category = SW.SWGet_Name("Category", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdMaterial.Rows[GrdMaterial.CurrentRow.Index].Cells[0].Value));
                if (Category == "Cut Bit")
                {
                    if (Convert.ToString(GrdMaterial.CurrentRow.Cells[0].Value) != "" && Convert.ToDouble(GrdMaterial.CurrentRow.Cells[5].Value) > 0)
                    {
                        GrpCutBit.BringToFront();
                        groupBox1.Visible = false;
                        groupBox3.Visible = false;
                        GrpRawMaterial.Visible = false;
                        GrpBlank.Visible = false;
                        GrpProduct.Visible = false;
                       
                        GrbShearing.Visible = false;
                        alternativegroupbox.Visible = false;
                        GrpCutBit.Visible = true;
                       
                        TxtCutBitItemCode.Text = Convert.ToString(GrdMaterial.Rows[GrdMaterial.CurrentRow.Index].Cells[0].Value);
                        TxtCutBitItemName.Text = Convert.ToString(GrdMaterial.Rows[GrdMaterial.CurrentRow.Index].Cells[1].Value);
                        TxtCutBitReqQty.Text = Convert.ToString(GrdMaterial.Rows[GrdMaterial.CurrentRow.Index].Cells[4].Value);

                        if (DtData72.Rows.Count > 0)
                        {
                            FillCutBitInnerGrid(DtData72, "DtData72");
                        }
                        else
                        {

                            DataTable dt = new DataTable();
                            dt = BL.ShearingReqSelect("CutBit", TxtCutBitItemCode.Text, "", "", "", "", "");
                            if (dt.Rows.Count > 0)
                            {
                                GrdCutBit.Rows.Clear();
                                int i = 0;
                                while (i < dt.Rows.Count)
                                {
                                    GrdCutBit.Rows.Add();
                                    GrdCutBit.Rows[i].Cells[0].Value = dt.Rows[i]["ItemCode"].ToString();
                                    GrdCutBit.Rows[i].Cells[1].Value = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["ItemCode"].ToString());
                                    GrdCutBit.Rows[i].Cells[2].Value = dt.Rows[i]["Length"].ToString();
                                    GrdCutBit.Rows[i].Cells[3].Value = dt.Rows[i]["Width"].ToString();
                                    GrdCutBit.Rows[i].Cells[4].Value = dt.Rows[i]["Quantity"].ToString();
                                    i += 1;
                                }
                                SW.SWRowHeaderNo(GrdCutBit);
                            }
                        }
                    }

                }
            }
        }
       
        private void FillInnerGrid(DataTable DataTab, String st)
        {
            try
            {
                if (Convert.ToString(GrdMaterial.Rows[GrdMaterial.CurrentRow.Index].Cells[0].Value) != String.Empty)
                {
 
                    String str = null;
                    str = DataTab.ToString();
                    if (st == "DtData8")
                    {
                        GridViewAlternat.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;

                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData8.Rows[inti]["Mainitemcode"].ToString() == txtalternativemainitem.Text ))
                            {
                                GridViewAlternat.Rows.Add();
                                GridViewAlternat.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["MatCode"].ToString();
                                GridViewAlternat.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["MatName"].ToString();
                                GridViewAlternat.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["Uom"].ToString();
                                GridViewAlternat.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["Qty"].ToString();
                                GridViewAlternat.Rows[intr].Cells[4].Value = DataTab.Rows[inti]["UOM"].ToString();
                                GridViewAlternat.Rows[intr].Cells[5].Value = DataTab.Rows[inti]["Length"].ToString();
                                GridViewAlternat.Rows[intr].Cells[6].Value = DataTab.Rows[inti]["Width"].ToString();
                                GridViewAlternat.Rows[intr].Cells[7].Value = DataTab.Rows[inti]["Thickness"].ToString();
                                GridViewAlternat.Rows[intr].Cells[8].Value = DataTab.Rows[inti]["Weight"].ToString(); 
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

        private void WeightTotal()
        {
            double Weight = 0.00, Component = 0.00, CutBit = 0.00, Scrap = 0.00, Fg = 0.00;
            for (int i = 0; i < GrdIssueItem.Rows.Count - 1; i++)
            {
                Weight += Convert.ToDouble(GrdIssueItem.Rows[i].Cells["InnerWeight"].Value);
                if (Convert.ToString(GrdIssueItem.Rows[i].Cells["InnerType"].Value) == "Component")
                {
                    Component += Convert.ToDouble(GrdIssueItem.Rows[i].Cells["InnerWeight"].Value);
                }
                else if (Convert.ToString(GrdIssueItem.Rows[i].Cells["InnerType"].Value) == "Cut Bit")
                {
                    CutBit += Convert.ToDouble(GrdIssueItem.Rows[i].Cells["InnerWeight"].Value);
                }
                else if (Convert.ToString(GrdIssueItem.Rows[i].Cells["InnerType"].Value) == "Scrap")
                {
                    Scrap += Convert.ToDouble(GrdIssueItem.Rows[i].Cells["InnerWeight"].Value);
                }
                else if (Convert.ToString(GrdIssueItem.Rows[i].Cells["InnerType"].Value) == "Finished")
                {
                    Fg += Convert.ToDouble(GrdIssueItem.Rows[i].Cells["InnerWeight"].Value);
                }

            }

            if (TxtScrapWeight.Text == "")
            {
                TxtScrapWeight.Text = "0.00";
            }
            if (TxtDeviation.Text == "")
            {
                TxtDeviation.Text = "0.0000";
            }

            if (TxtshearWeight.Text == "")
            {
                TxtshearWeight.Text = "0.00";
            }

            TxtTotalWeightShearing.Text = Convert.ToDouble(Weight + Convert.ToDouble(TxtScrapWeight.Text) + Convert.ToDouble(TxtDeviation.Text)).ToString("0.0000");
            TxtBalance.Text = Convert.ToDouble(Convert.ToDouble(TxtshearWeight.Text) - (Weight + Convert.ToDouble(TxtScrapWeight.Text) + Convert.ToDouble(TxtDeviation.Text))).ToString("0.00");
            TxtComPonent.Text = Component.ToString();
            TxtCutBit.Text = CutBit.ToString();
            txtfgWeight.Text = Fg.ToString();
            Txtscrap.Text = Convert.ToDouble(Scrap + Convert.ToDouble(TxtScrapWeight.Text)).ToString();
            Scrap = Convert.ToDouble(Txtscrap.Text);
            if (Scrap > 0)
            {
                Txtscrapper.Text = Math.Round((Scrap / (Component + Fg + CutBit)) * 100, 2).ToString();
            }
            if (Convert.ToDouble(TxtshearWeight.Text) != Convert.ToDouble(TxtTotalWeightShearing.Text))
            {
                TxtTotalWeightShearing.BackColor = Color.Red;
            }
            else
            {
                TxtTotalWeightShearing.BackColor = Color.Green;
            }
        }
    
        private void WeightCal1()
        {
            double weight = 0.00, IssQty = 0.00, Area = 0.00, Density = 0.00;

            if (Convert.ToString(GrdIssueItem.CurrentRow.Cells["InnerType"].Value) == "Finished")
            {
                if (Convert.ToString(GrdIssueItem.CurrentRow.Cells["InnerItemCode"].Value) != "")
                {
                    string Item = GrdIssueItem.CurrentRow.Cells["InnerItemCode"].Value.ToString();
                    string MainItem = SW.SWGet_Name("Itemcode", "tbl_Flowprocessdt", "RetItemCode", Item);
                    DataSet Dtitem = new DataSet();
                    DataTable Dt = new DataTable();
                    Dtitem = BL.SelectSCDcDS("", "GetBomItem", "", MainItem, "", "", "", "", Dt);
                    if (Dtitem.Tables[0].Rows.Count > 0)
                    {
                        for (int i = 0; i < Dtitem.Tables[0].Rows.Count; i++)
                        {
                            string BlankItem = Dtitem.Tables[0].Rows[i]["MaterialCode"].ToString();
                            Double Weit = Convert.ToDouble(Dtitem.Tables[0].Rows[i]["WeightQty"]);
                            weight = weight + Weit;
                        }
                    }
                    if (Convert.ToString(GrdIssueItem.CurrentRow.Cells["InnerQty"].Value) == "")
                    {
                        GrdIssueItem.CurrentRow.Cells["InnerQty"].Value = "0.00";
                    }
                    IssQty = Convert.ToDouble(GrdIssueItem.CurrentRow.Cells["InnerQty"].Value);
                    //Area = ((Length * Width * Thickness * Density)/1000000) * IssQty;
                    Area = weight * IssQty;
                    GrdIssueItem.CurrentRow.Cells["InnerWeight"].Value = Area;



                }

            }
            else
            {
                if (Convert.ToString(GrdIssueItem.CurrentRow.Cells["InnerItemCode"].Value) != "")
                {

                    weight = Convert.ToDouble(SW.SWGet_Name("WeightQty", "Tbl_ItemHd", "ItemCode", GrdIssueItem.CurrentRow.Cells["InnerItemCode"].Value.ToString()));
                    if (Convert.ToString(GrdIssueItem.CurrentRow.Cells["InnerQty"].Value) == "")
                    {
                        GrdIssueItem.CurrentRow.Cells["InnerQty"].Value = "0.00";
                    }
                    IssQty = Convert.ToDouble(GrdIssueItem.CurrentRow.Cells["InnerQty"].Value);
                    //Area = ((Length * Width * Thickness * Density)/1000000) * IssQty;
                    Area = weight * IssQty;
                    GrdIssueItem.CurrentRow.Cells["InnerWeight"].Value = Area;

                }
                else
                {
                    Density = Convert.ToDouble(SW.SWGet_Name("Density", "Tbl_ItemHd", "ItemCode", TxtShearingItemCode.Text));

                    if (Convert.ToString(GrdIssueItem.CurrentRow.Cells["InnerQty"].Value) == "")
                    {
                        GrdIssueItem.CurrentRow.Cells["InnerQty"].Value = "0.00";
                    }
                    IssQty = Convert.ToDouble(GrdIssueItem.CurrentRow.Cells["InnerQty"].Value);
                    //Area = ((Length * Width * Thickness * Density)/1000000) * IssQty;

                    SW.MaterialWeightCalculation(Convert.ToString(GrdIssueItem.CurrentRow.Cells["InnerItemCode"].Value), Convert.ToDouble(Density), Convert.ToString(GrdIssueItem.CurrentRow.Cells["InnerLength"].Value), Convert.ToString(GrdIssueItem.CurrentRow.Cells["InnerWidth"].Value), Convert.ToString(GrdIssueItem.CurrentRow.Cells["InnerThickNess"].Value), out Area);
                    // Area = (Density * Convert.ToDouble(GrdIssueItem.CurrentRow.Cells[4].Value) * Convert.ToDouble(GrdIssueItem.CurrentRow.Cells[5].Value) * Convert.ToDouble(GrdIssueItem.CurrentRow.Cells[6].Value)) / 1000000;
                    GrdIssueItem.CurrentRow.Cells["InnerWeight"].Value = Area * IssQty;
                }
            }


            WeightTotal();
            if (Convert.ToDouble(TxtshearWeight.Text) != Convert.ToDouble(TxtTotalWeightShearing.Text))
            {
                TxtTotalWeightShearing.BackColor = Color.Red;
            }
            else
            {
                TxtTotalWeightShearing.BackColor = Color.Green;
            }
        }
        private void InnerDataCheck(DataTable DataTab, String st)
        {
            try
            {

                String str = null;
                str = DataTab.ToString();
                if (st == "DtData1")
                {
                    int inti = 0;
                    int intj = 0;
                    intj = DataTab.Rows.Count;
                    for (inti = 0; inti <= intj - 1; inti++)
                    {
                        if ((DataTab.Rows[inti]["ItemCode"].ToString() == TxtShearingItemCode.Text))
                        {
                            Flag = false;
                            return;
                        }
                        else
                        {
                            Flag = true;
                        }
                    }
                }
                else if (st == "DtData6")
                {
                    int inti = 0;
                    int intj = 0;
                    intj = DataTab.Rows.Count;
                    for (inti = 0; inti <= intj - 1; inti++)
                    {
                        if ((DataTab.Rows[inti]["ItemCode"].ToString() == TxtShearingItemCode.Text))
                        {
                            Flag = false;
                            return;
                        }
                        else
                        {
                            Flag = true;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void FillInnerGrid5(DataTable DataTab, string st)
        {
            try
            {
                if (GrdMaterial.CurrentRow.Cells[0].Value.ToString() != string.Empty)
                {
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtData5")
                    {
                        GrdIssueItem.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData5.Rows[inti]["EntryNo"].ToString() == TxtLocationCode.Text + TxtEntryno.Text + "/" + TxtAccYear.Text.Trim()) && (DtData5.Rows[inti]["ItemCode"].ToString() == Convert.ToString(GrdMaterial.CurrentRow.Cells[0].Value)) && (DtData5.Rows[inti]["LayoutNo"].ToString() == Convert.ToString(GrdMaterial.CurrentRow.Cells[11].Value)))
                            {
                                GrdIssueItem.Rows.Add();
                                GrdIssueItem.Rows[intr].Cells["InnerItemCode"].Value = DataTab.Rows[inti]["MaterialCode"].ToString();
                                GrdIssueItem.Rows[intr].Cells["InnerItemName"].Value = DataTab.Rows[inti]["MaterialName"].ToString();
                                GrdIssueItem.Rows[intr].Cells["InnerUom"].Value = DataTab.Rows[inti]["UOM"].ToString();
                                GrdIssueItem.Rows[intr].Cells["InnerQty"].Value = DataTab.Rows[inti]["ReqQty"].ToString();
                                GrdIssueItem.Rows[intr].Cells["InnerLength"].Value = DataTab.Rows[inti]["Length"].ToString();
                                GrdIssueItem.Rows[intr].Cells["InnerWidth"].Value = DataTab.Rows[inti]["Width"].ToString();
                                GrdIssueItem.Rows[intr].Cells["InnerThickNess"].Value = DataTab.Rows[inti]["Thickness"].ToString();
                                GrdIssueItem.Rows[intr].Cells["InnerWeight"].Value = DataTab.Rows[inti]["Weight"].ToString();
                                GrdIssueItem.Rows[intr].Cells["InnerType"].Value = DataTab.Rows[inti]["StockType"].ToString();
                                GrdIssueItem.Rows[intr].Cells["InnerPo"].Value = DataTab.Rows[inti]["PoNo"].ToString();
                                intr += 1;
                            }
                        }
                        SW.SWRowHeaderNo(GrdIssueItem);
                    }
                    else if (st == "DtData6")
                    {
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData6.Rows[inti]["EntryNo"].ToString() == TxtLocationCode.Text + TxtEntryno.Text + "/" + TxtAccYear.Text.Trim()) && (DtData6.Rows[inti]["ItemCode"].ToString() == Convert.ToString(GrdMaterial.CurrentRow.Cells[0].Value)) && (DtData6.Rows[inti]["LayoutNo"].ToString() == Convert.ToString(GrdMaterial.CurrentRow.Cells[11].Value)))
                            {
                                TxtScrapCode.Text = DataTab.Rows[inti]["ScrapItemCode"].ToString();
                                TxtScrapItemName.Text = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", TxtScrapCode.Text);
                                TxtScrapWeight.Text = DataTab.Rows[inti]["ScrapWeight"].ToString();
                                TxtDeviation.Text = DataTab.Rows[inti]["Deviation"].ToString();
                                intr += 1;
                            }
                        }
                    }
                    SW.SWRowHeaderNo(GrdIssueItem);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void InnerDataDel5(DataTable DT1)
        {
            try
            {
                String EntryNo = Convert.ToString(TxtLocationCode.Text + TxtEntryno.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        String PartCode = Convert.ToString(GrdMaterial.CurrentRow.Cells[0].Value);
                        String LayoutNo = Convert.ToString(GrdMaterial.CurrentRow.Cells[11].Value);

                        if ((DtData5.Rows[j - 1][0].ToString() == EntryNo) && DtData5.Rows[j - 1][1].ToString() == PartCode && DtData5.Rows[j - 1]["LayoutNo"].ToString() == LayoutNo)
                        {
                            DtData5.Rows.Remove(DtData5.Rows[j - 1]);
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

        private void InnerDataDel6(DataTable DT1)
        {
            try
            {
                String EntryNo = Convert.ToString(TxtLocationCode.Text + TxtEntryno.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        String PartCode = Convert.ToString(GrdMaterial.CurrentRow.Cells[0].Value);
                        String LayoutNo = Convert.ToString(GrdMaterial.CurrentRow.Cells[11].Value);

                        if ((DtData6.Rows[j - 1][0].ToString() == EntryNo) && DtData6.Rows[j - 1][1].ToString() == PartCode && DtData6.Rows[j - 1]["LayoutNo"].ToString() == LayoutNo)
                        {
                            DtData6.Rows.Remove(DtData6.Rows[j - 1]);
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

        private void button4_Click(object sender, EventArgs e)
        {

            string standard = "";
            string grade = "";
            double length = 0.00;
            double width = 0.00;
            double thickness = 0.00;


            WeightTotal();
            if (Convert.ToDouble(TxtshearWeight.Text) != Convert.ToDouble(TxtTotalWeightShearing.Text))
            {
                MessageBox.Show("Input Weight and Output Weight Mismatched", SW.strCompanyName);
                return;
            }
            InnerDataDel5(DtData5);
            InnerDataDel6(DtData6);

            string com = TxtLocationCode.Text + TxtEntryno.Text + "/" + TxtAccYear.Text;
            for (int i = 0; i < GrdIssueItem.Rows.Count - 1; i++)
            {
                DRow5 = DtData5.NewRow();
                DRow5["EntryNo"] = Convert.ToString(com);
                DRow5["ItemCode"] = GrdMaterial.CurrentRow.Cells[0].Value;
                DRow5["LayoutNo"] = GrdMaterial.CurrentRow.Cells[11].Value;
                DRow5["ReceivedQty"] = GrdMaterial.CurrentRow.Cells[4].Value;
                DRow5["MaterialCode"] = GrdIssueItem.Rows[i].Cells["InnerItemCode"].Value;
                DRow5["MaterialName"] = GrdIssueItem.Rows[i].Cells["InnerItemName"].Value;
                DRow5["UOM"] = GrdIssueItem.Rows[i].Cells["InnerUom"].Value;
                DRow5["ReqQty"] = GrdIssueItem.Rows[i].Cells["InnerQty"].Value;
                DRow5["Length"] = GrdIssueItem.Rows[i].Cells["InnerLength"].Value;
                DRow5["Width"] = GrdIssueItem.Rows[i].Cells["InnerWidth"].Value;
                DRow5["Thickness"] = GrdIssueItem.Rows[i].Cells["InnerThickNess"].Value;
                DRow5["Weight"] = GrdIssueItem.Rows[i].Cells["InnerWeight"].Value;
                DRow5["StockType"] = GrdIssueItem.Rows[i].Cells["InnerType"].Value;
                DRow5["PoNo"] = GrdIssueItem.Rows[i].Cells["InnerPo"].Value;
                DRow5["RowNo"] = Convert.ToInt16(GrdMaterial.CurrentRow.Index + 1);
                DRow5["SLNO"] = Convert.ToInt32(i) + 1;
                DtData5.Rows.Add(DRow5);
                DtAllocate5 = DtData5;
            }

            if (TxtScrapCode.Text != "")
            {
                DRow6 = DtData6.NewRow();
                DRow6["EntryNo"] = Convert.ToString(com);
                DRow6["ItemCode"] = GrdMaterial.CurrentRow.Cells[0].Value;
                DRow6["LayoutNo"] = GrdMaterial.CurrentRow.Cells[11].Value;
                DRow6["ScrapItemCode"] = TxtScrapCode.Text;
                DRow6["ScrapWeight"] = TxtScrapWeight.Text == "" ? "0.00" : TxtScrapWeight.Text;
                DRow6["Deviation"] = TxtDeviation.Text == "" ? "0.0000" : TxtDeviation.Text;
                DRow6["ComponentWeight"] = TxtComPonent.Text == "" ? "0.00" : TxtComPonent.Text;
                DRow6["CutBitWeight"] = TxtCutBit.Text == "" ? "0.00" : TxtCutBit.Text;
                DRow6["ScrapPer"] = Txtscrapper.Text == "" ? "0.00" : Txtscrapper.Text;
                DRow6["TotalWeight"] = TxtTotalWeightShearing.Text == "" ? "0.00" : TxtTotalWeightShearing.Text;
                DRow6["PType"] = "ShearingReq";
                DtData6.Rows.Add(DRow6);
                DtAllocate6 = DtData6;
            }

            MainVisibleStatus("Enable");

            GrbShearing.Visible = false;
            GrbShearing.Visible = true;
            GrpProduct.Visible = true;
            GrpBlank.Visible = true;
            groupBox1.Visible = true;
            GrpRawMaterial.Visible = true;
            groupBox3.Visible = true;

            GrbShearing.SendToBack();
            GrbShearing.BringToFront();
            GrpProduct.BringToFront();
            GrpBlank.BringToFront();
            groupBox1.BringToFront();
            groupBox3.BringToFront();
            GrpRawMaterial.BringToFront();


            standard = TxtStandard.Text;
            grade = txtGrade.Text;

            for (int j = 0; j < GrdIssueItem.Rows.Count - 1; j++)
            {
                if (Convert.ToString(GrdIssueItem.Rows[j].Cells[0].Value) == "Cut Bit" && Convert.ToString(GrdIssueItem.Rows[j].Cells[1].Value) == "")
                {
                    length += Convert.ToDouble(GrdIssueItem.Rows[j].Cells[5].Value);
                    width += Convert.ToDouble(GrdIssueItem.Rows[j].Cells[6].Value);
                    thickness += Convert.ToDouble(GrdIssueItem.Rows[j].Cells[7].Value);


                    //DataTable DTFillnew = new DataTable();
                    //DTFillnew = BL.ShearingLayout(standard, grade, Convert.ToString(thickness), 0, Convert.ToString(length), Convert.ToString(width), "FillGridItem", new DataTable(), new DataTable(), new DataTable());
                    DataTable DTFillnew = new DataTable();
                    DTFillnew = BL.ShearingReqSelect("FillGridItem", standard, grade, Convert.ToString(thickness), Convert.ToString(length), Convert.ToString(width), "");

                    if (DTFillnew.Rows.Count > 0)
                    {
                        MessageBox.Show("This Entry in row '" + j + "' already exists in Item Master with ItemCode :'" + DTFillnew.Rows[0]["Itemcode"].ToString() + "'");
                        //MainVisibleStatus("Enable");


                        GrbShearing.Visible = true;
                        GrpProduct.Visible = false;
                        GrpBlank.Visible = false;
                        groupBox1.Visible = false;
                        GrpRawMaterial.Visible = false;
                        groupBox3.Visible = false;

                        GrbShearing.BringToFront();
                        GrpProduct.SendToBack();
                        GrpBlank.SendToBack();
                        groupBox1.SendToBack();
                        groupBox3.SendToBack();
                        GrpRawMaterial.SendToBack();


                    }
                    else
                    {

                        GrbShearing.Visible = false;
                       
                        GrpProduct.Visible = true;
                        GrpBlank.Visible = true;
                        groupBox1.Visible = true;
                        GrpRawMaterial.Visible = true;
                        groupBox3.Visible = true;

                        GrbShearing.SendToBack();
                        GrpProduct.BringToFront();
                        GrpBlank.BringToFront();
                        groupBox1.BringToFront();
                        groupBox3.BringToFront();
                        GrpRawMaterial.BringToFront();
                    }
                }
            }

        }

        private void MainVisibleStatus(String Status)
        {
            if (Status == "Disable")
            {
                foreach (Control ReadOblyFl in this.Controls)
                {
                    if (ReadOblyFl is TextBox)
                        ((TextBox)ReadOblyFl).Visible = false;
                    if (ReadOblyFl is Label)
                        ((Label)ReadOblyFl).Visible = false;
                    if (ReadOblyFl is ComboBox)
                        ((ComboBox)ReadOblyFl).Visible = false;
                    if (ReadOblyFl is Button)
                        ((Button)ReadOblyFl).Visible = false;
                }
            }
            else if (Status == "Enable")
            {
                foreach (Control ReadOblyFl in this.Controls)
                {
                    if (ReadOblyFl is TextBox)
                        ((TextBox)ReadOblyFl).Visible = true;
                    if (ReadOblyFl is Label)
                        ((Label)ReadOblyFl).Visible = true;
                    if (ReadOblyFl is ComboBox)
                        ((ComboBox)ReadOblyFl).Visible = true;
                    if (ReadOblyFl is Button)
                        ((Button)ReadOblyFl).Visible = true;
                }
            }
        }

        private void BtnShearingCancel_Click(object sender, EventArgs e)
        {

            MainVisibleStatus("Enable");

            GrbShearing.Visible = false;
            GrbShearing.Visible = true;
            GrpProduct.Visible = true;
            GrpBlank.Visible = true;
            groupBox1.Visible = true;
            GrpRawMaterial.Visible = true;
            groupBox3.Visible = true;

            GrbShearing.SendToBack();
            GrbShearing.BringToFront();
            GrpProduct.BringToFront();
            GrpBlank.BringToFront();
            groupBox1.BringToFront();
            groupBox3.BringToFront();
            GrpRawMaterial.BringToFront();

        }

        private void GrdIssueItem_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdIssueItem.CurrentCell.ColumnIndex == 4 || GrdIssueItem.CurrentCell.ColumnIndex == 5 || GrdIssueItem.CurrentCell.ColumnIndex == 6 || GrdIssueItem.CurrentCell.ColumnIndex == 7)
            {
                WeightCal1();
            }
            else if (GrdIssueItem.CurrentCell.ColumnIndex == 8)
            {
                WeightTotal();
            }
            if (GrdIssueItem.CurrentCell.ColumnIndex == 0)
            {
                if (Convert.ToString(GrdIssueItem.CurrentRow.Cells[1].Value) != "" && Convert.ToString(GrdIssueItem.CurrentRow.Cells[1].Value) != null)
                {
                    if (Convert.ToString(GrdIssueItem.CurrentRow.Cells[0].Value) == "Component")
                    {
                        GrdIssueItem.CurrentRow.Cells[5].ReadOnly = true;
                        GrdIssueItem.CurrentRow.Cells[6].ReadOnly = true;
                        GrdIssueItem.CurrentRow.Cells[7].ReadOnly = true;
                    }
                    else if (Convert.ToString(GrdIssueItem.CurrentRow.Cells[0].Value) == "Cut Bit")
                    {
                        GrdIssueItem.CurrentRow.Cells[5].ReadOnly = false;
                        GrdIssueItem.CurrentRow.Cells[6].ReadOnly = false;
                        GrdIssueItem.CurrentRow.Cells[7].ReadOnly = true;
                    }
                }
            }
           // WeightTotal();
        }

        private void BtnLoad_Click(object sender, EventArgs e)
        {
            try
            {
                if (TxtLayOutNo.Text != "" && TxtShearingItemCode.Text != "")
                {
                    DataTable Dt = new DataTable();
                    Dt = BL.ShearingReqSelect("FillLayoutNo", TxtLayOutNo.Text, MdlAuto.StrAccYear, TxtShearingItemCode.Text, TxtFrom.Text, TxtTo.Text, TxtSLocCode.Text);
                    //Dt = BL.SelectSCDc("", "FillLayoutNo", TxtLocationCode.Text, TxtShearingItemCode.Text, TxtLayOutNo.Text, "", "", "", Dt);
                    if (Dt.Rows.Count > 0)
                    {
                        GrdIssueItem.Rows.Clear();
                        for (int i = 0; i < Dt.Rows.Count; i++)
                        {
                            GrdIssueItem.Rows.Add();
                            GrdIssueItem.Rows[i].Cells[0].Value = Dt.Rows[i]["StockType"].ToString();
                            GrdIssueItem.Rows[i].Cells[1].Value = Dt.Rows[i]["MaterialCode"].ToString();
                            GrdIssueItem.Rows[i].Cells[2].Value = Dt.Rows[i]["ItemName"].ToString();
                            GrdIssueItem.Rows[i].Cells[3].Value = Dt.Rows[i]["Uom"].ToString();
                            GrdIssueItem.Rows[i].Cells[4].Value = Dt.Rows[i]["Qty"].ToString();
                            GrdIssueItem.Rows[i].Cells[5].Value = Dt.Rows[i]["Length"].ToString();
                            GrdIssueItem.Rows[i].Cells[6].Value = Dt.Rows[i]["Width"].ToString();
                            GrdIssueItem.Rows[i].Cells[7].Value = Dt.Rows[i]["Thickness"].ToString();
                            GrdIssueItem.Rows[i].Cells[8].Value = Dt.Rows[i]["Weight"].ToString();

                        }
                    }
                }
                else
                {
                    MessageBox.Show("LayouNo not available for this Entry");
                    return;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdIssueItem_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode;
            if (GrdIssueItem.CurrentCell.ColumnIndex == 1)
            {

                keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdIssueItem.CurrentRow.Cells["InnerType"].Value != null)
                    {
                        if (GrdIssueItem.CurrentRow.Cells["InnerType"].Value.ToString() != "")
                        {
                            if (GrdIssueItem.CurrentRow.Cells["InnerType"].Value.ToString() != "Finished")
                            {
                                Callsearch("InnerItem");
                                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ShearingReq");
                                FrmV.ShowDialog(this);

                            }
                            else
                            {
                                Callsearch("InnerItemFG");
                                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
                                FrmV.ShowDialog(this);

                            }
                        }
                        else
                        {
                            MessageBox.Show("Please select the Type", SW.strCompanyName);
                            return;
                        }
                    }

                    else
                    {
                        MessageBox.Show("Please select the Type", SW.strCompanyName);
                        return;
                    }
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            }
            else if (GrdIssueItem.CurrentCell.ColumnIndex == 11)
            {
                keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdIssueItem.CurrentRow.Cells["InnerType"].Value != null)
                    {
                        if (GrdIssueItem.CurrentRow.Cells["InnerType"].Value.ToString() == "Component")
                        {
                            Callsearch("InnerPo");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ShearingReq");
                            FrmV.ShowDialog(this);
                        }
                    }
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            }

            keyCode = (int)Keys.F2;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;

                SW.SWGridLastColRowGen(GrdIssueItem, 0, 13);
            }
            if ((int)e.KeyCode == keyCode)
            {
                if (GrdIssueItem.Rows.Count > 0)
                {
                    String JobCardNo, PartCode, LayoutNo;
                    PartCode = Convert.ToString(GrdMaterial.CurrentRow.Cells[0].Value);
                    LayoutNo = Convert.ToString(GrdMaterial.CurrentRow.Cells[11].Value);

                    SW.STRowDelete(GrdIssueItem);
                    InnerDataDelF25(DtData1, "", PartCode, LayoutNo);
                }
            }
            SW.SWRowHeaderNo(GrdIssueItem);
        }

        private void GrdIssueItem_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdIssueItem.CurrentCell.ColumnIndex == 1)
            {
                if (GrdIssueItem.CurrentRow.Cells["InnerType"].Value != null)
                {
                    if (GrdIssueItem.CurrentRow.Cells["InnerType"].Value.ToString() != "")
                    {
                        if (GrdIssueItem.CurrentRow.Cells["InnerType"].Value.ToString() != "Finished")
                        {
                            Callsearch("InnerItem");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ShearingReq");
                            FrmV.ShowDialog(this);

                        }
                        else
                        {
                            Callsearch("InnerItemFG");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ShearingReq");
                            FrmV.ShowDialog(this);

                        }

                    }
                    else
                    {
                        MessageBox.Show("Please select the Type", SW.strCompanyName);
                        return;
                    }
                }
                else
                {
                    MessageBox.Show("Please select the Type", SW.strCompanyName);
                    return;
                }
            }
            if (GrdIssueItem.CurrentCell.ColumnIndex == 11)
            {
                if (GrdIssueItem.CurrentRow.Cells["InnerType"].Value != null)
                {
                    if (GrdIssueItem.CurrentRow.Cells["InnerType"].Value.ToString() == "Component")
                    {
                        Callsearch("InnerPo");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ShearingReq");
                        FrmV.ShowDialog(this);
                    }
                }
            }


        }

        private void GrdIssueItem_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (GrdIssueItem.CurrentCell.ColumnIndex == 1)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (GrdIssueItem.CurrentRow.Cells["InnerType"].Value != null)
                    {
                        if (GrdIssueItem.CurrentRow.Cells["InnerType"].Value.ToString() != "")
                        {
                            if (GrdIssueItem.CurrentRow.Cells["InnerType"].Value.ToString() != "Finished")
                            {
                                Callsearch("InnerItem");
                                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ShearingReq");
                                FrmV.ShowDialog(this);
                                e.Handled = true;
                            }
                            else
                            {
                                Callsearch("InnerItemFG");
                                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ShearingReq");
                                FrmV.ShowDialog(this);
                                e.Handled = true;
                            }
                        }
                        else
                        {
                            MessageBox.Show("Please select the Type", SW.strCompanyName);
                            return;
                        }
                    }
                    else
                    {
                        MessageBox.Show("Please select the Type", SW.strCompanyName);
                        return;
                    }

                }
                e.Handled = true;
            }
            else if (GrdIssueItem.CurrentCell.ColumnIndex == 11)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (GrdIssueItem.CurrentRow.Cells["InnerType"].Value != null)
                    {
                        if (GrdIssueItem.CurrentRow.Cells["InnerType"].Value.ToString() == "Component")
                        {
                            Callsearch("InnerPo");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ShearingReq");
                            FrmV.ShowDialog(this);
                        }
                    }
                }
                e.Handled = true;
            }
        }

        private void GrdIssueItem_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdIssueItem);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdIssueItem_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdIssueItem);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtScrapCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("ScrapCode");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ShearingReq");
            FrmV.Show(this);
        }

        private void TxtScrapCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("ScrapCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ShearingReq");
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

        private void TxtScrapCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("ScrapCode");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ShearingReq");
                FrmV.Show(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void TxtDeviation_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (MdlAuto.CompanyName != "Good Rich Gasket Pvt.Ltd.")
            {
                SW.FlexAllowNumeric(TxtDeviation, e);
            }
            else
            {
                SW.FlexAllowNumericFive(TxtDeviation, e);
            }
        }

        private void TxtDeviation_TabIndexChanged(object sender, EventArgs e)
        {

        }

        private void TxtDeviation_TextChanged(object sender, EventArgs e)
        {
            if (TxtDeviation.Text != "")
            {
                String Weight = TxtshearWeight.Text;
                String Deviation = "0.00";
                Double DEV = 0.00;
                if (Weight == "")
                {
                    Weight = "0.00";
                }
                if (Convert.ToDouble(Weight) > 0.00)
                {
                    Deviation = TxtDeviation.Text;
                    if (Deviation == "")
                    {
                        Deviation = "0.00";
                    }
                    if (Convert.ToDouble(Deviation) > 0)
                    {
                        DEV = (Convert.ToDouble(Weight) * 0.3) / 100;
                    }

                }
                if (Convert.ToDouble(Deviation) > DEV)
                {
                    MessageBox.Show("0.3 % of Total Input Weight is " + DEV + "  More than this Weight not allowed");
                    TxtDeviation.Text = "0.00";

                }

            }
        }

        private void TxtDeviation_Validated(object sender, EventArgs e)
        {
            if (TxtDeviation.Text == "" || TxtDeviation.Text == "." || TxtDeviation.Text == "0.")
            {
                TxtDeviation.Text = "0.00";
            }
            WeightTotal();
        }

        private void GrdIssueItem_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            if (Convert.ToString(GrdIssueItem.CurrentRow.Cells[0].Value) == "Cut Bit")
            {
                if (GrdIssueItem.CurrentCell.ColumnIndex == 5 || GrdIssueItem.CurrentCell.ColumnIndex == 6 || GrdIssueItem.CurrentCell.ColumnIndex == 7 || GrdIssueItem.CurrentCell.ColumnIndex == 0)
                {
                    GrdIssueItem.CurrentRow.Cells[7].Value = TxtThickness.Text;
                }
            }
            if (GrdIssueItem.CurrentCell.ColumnIndex == 0)
            {
                if (Convert.ToString(GrdIssueItem.CurrentRow.Cells[1].Value) != "" && Convert.ToString(GrdIssueItem.CurrentRow.Cells[1].Value) != null)
                {
                    if (Convert.ToString(GrdIssueItem.CurrentRow.Cells[0].Value) == "Component")
                    {
                        GrdIssueItem.CurrentRow.Cells[5].ReadOnly = true;
                        GrdIssueItem.CurrentRow.Cells[6].ReadOnly = true;
                        GrdIssueItem.CurrentRow.Cells[7].ReadOnly = true;
                    }
                    else if (Convert.ToString(GrdIssueItem.CurrentRow.Cells[0].Value) == "Cut Bit")
                    {
                        GrdIssueItem.CurrentRow.Cells[5].ReadOnly = false;
                        GrdIssueItem.CurrentRow.Cells[6].ReadOnly = false;
                        GrdIssueItem.CurrentRow.Cells[7].ReadOnly = true;
                    }
                }
            }
        }

        private void GrdIssueItem_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            if (Convert.ToString(GrdIssueItem.CurrentRow.Cells[0].Value) == "Cut Bit")
            {
                if (GrdIssueItem.CurrentCell.ColumnIndex == 5 || GrdIssueItem.CurrentCell.ColumnIndex == 6 || GrdIssueItem.CurrentCell.ColumnIndex == 7 || GrdIssueItem.CurrentCell.ColumnIndex == 0)
                {
                    GrdIssueItem.CurrentRow.Cells[7].Value = TxtThickness.Text;
                }
            }

            if (GrdIssueItem.CurrentCell.ColumnIndex == 0)
            {
                if (Convert.ToString(GrdIssueItem.CurrentRow.Cells[1].Value) != "" && Convert.ToString(GrdIssueItem.CurrentRow.Cells[1].Value) != null)
                {
                    if (Convert.ToString(GrdIssueItem.CurrentRow.Cells[0].Value) == "Component")
                    {
                        GrdIssueItem.CurrentRow.Cells[5].ReadOnly = true;
                        GrdIssueItem.CurrentRow.Cells[6].ReadOnly = true;
                        GrdIssueItem.CurrentRow.Cells[7].ReadOnly = true;
                    }
                    else if (Convert.ToString(GrdIssueItem.CurrentRow.Cells[0].Value) == "Cut Bit")
                    {
                        GrdIssueItem.CurrentRow.Cells[5].ReadOnly = false;
                        GrdIssueItem.CurrentRow.Cells[6].ReadOnly = false;
                        GrdIssueItem.CurrentRow.Cells[7].ReadOnly = true;
                    }
                }
            }
        }

        private void AlterOK_Click(object sender, EventArgs e)
        {
           if (SW.SWGridValidate(GridViewAlternat))
           
            {
            AlterWeightCal();
          
            InnerDataDel8(DtData8);
          
            string com = TxtLocationCode.Text + TxtEntryno.Text + "/" + TxtAccYear.Text;
            for (int i = 0; i < GridViewAlternat.RowCount - 1; i++)
            {
                DRow8 = DtData8.NewRow();
                DRow8["RequestNo"] = Convert.ToString(com);
                DRow8["MainItemCode"] = Convert.ToString(GrdMaterial.CurrentRow.Cells[0].Value);
                DRow8["MatCode"] = Convert.ToString(GridViewAlternat.Rows[i].Cells[0].Value);
                DRow8["MatName"] = Convert.ToString(GridViewAlternat.Rows[i].Cells[1].Value);
                DRow8["Uom"] = Convert.ToString(GridViewAlternat.Rows[i].Cells[2].Value);
                DRow8["Qty"] = Convert.ToString(GridViewAlternat.Rows[i].Cells[4].Value);
                DRow8["Length"] = Convert.ToString(GridViewAlternat.Rows[i].Cells[5].Value);
                DRow8["Width"] = Convert.ToString(GridViewAlternat.Rows[i].Cells[6].Value);
                DRow8["Thickness"] = Convert.ToString(GridViewAlternat.Rows[i].Cells[7].Value);
                DRow8["Weight"] = Convert.ToString(GridViewAlternat.Rows[i].Cells[7].Value);       
                DRow8["SLNO"] = Convert.ToInt32(i + 1);
                DRow8["ROWNO"] = Convert.ToInt32(GrdMaterial.CurrentCell.RowIndex);
                DtData8.Rows.Add(DRow8);
                DtAllocate8 = DtData8;
            }

            }
            GrdMaterial.CurrentRow.Cells[10].Value = txttotalweight.Text ;
            MainVisibleStatus("Enable");
            GrbShearing.Visible = false;
            alternativegroupbox.Visible = false;
            GrbShearing.Visible = true;
            GrpProduct.Visible = true;
            GrpBlank.Visible = true;
            groupBox1.Visible = true;
            GrpRawMaterial.Visible = true;
            groupBox3.Visible = true;


        }

        private void AlterCancel_Click(object sender, EventArgs e)
        {
            MainVisibleStatus("Enable");

            GrbShearing.Visible = false;
            alternativegroupbox.Visible = false;
            GrbShearing.Visible = true;
            GrpProduct.Visible = true;
            GrpBlank.Visible = true;
            groupBox1.Visible = true;
            GrpRawMaterial.Visible = true;
            groupBox3.Visible = true;

 
        }

        private void GridViewAlternat_CellContentDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GridViewAlternat.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("AlterSheet");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ShearingReq");
                    FrmV.Show(this);
                }
                
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridViewAlternat_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            if (GridViewAlternat.CurrentCell.ColumnIndex == 4)
            {
                AlterWeightCal();
            }
        }

        private void GridViewAlternat_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GridViewAlternat.CurrentCell.ColumnIndex == 0)
                {
                    label12.Visible = true;
                }
                if (GridViewAlternat.RowCount > 1)
                {
                    label11.Visible = true;
                }
                else
                {
                    label11.Visible = false;
                }
                label13.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridViewAlternat_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GridViewAlternat.RowCount > 1)
                {
                    label11.Visible = true;
                }
                else
                {
                    label11.Visible = false;
                }
                label12.Visible = false;
                label13.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridViewAlternat_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GridViewAlternat, 0, 13);
                }
                if (GridViewAlternat.CurrentCell.ColumnIndex == 0)
                {
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("AlterSheet");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ShearingReq");
                        FrmV.Show(this);
                    }
                }
                 
                if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GridViewAlternat);
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GridViewAlternat.Rows.Insert(GridViewAlternat.CurrentRow.Index, DataGrid);
                }
                

              

                SW.SWRowHeaderNo(GridViewAlternat);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridViewAlternat_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    if (GridViewAlternat.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("AlterSheet");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ShearingReq");
                        FrmV.Show(this);
                    }
                   
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridViewAlternat_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GridViewAlternat);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridViewAlternat_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GridViewAlternat);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSLocCode_TextChanged(object sender, EventArgs e)
        {

        }


        private void CutBitDataDel(DataTable DT2)
        {
            try
            {
                string VntSchNo;
                VntSchNo = Convert.ToString(TxtLocationCode.Text) + Convert.ToString(TxtEntryno.Text) + "/" + Convert.ToString(TxtAccYear.Text);
                int j = 0;
                j = DT2.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        string MachineCode = Convert.ToString(GrdMaterial.CurrentRow.Cells[0].Value);
                        if ((DtData72.Rows[j - 1]["ReqNo"].ToString() == VntSchNo & (DtData72.Rows[j - 1]["ItemCode"].ToString() == MachineCode)))
                        {
                            DtData72.Rows.Remove(DtData72.Rows[j - 1]);
                        }
                        j -= 1;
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

        public void DataTable_CutBit()
        {
            try
            {
                string com = TxtLocationCode.Text + TxtEntryno.Text + "/" + TxtAccYear.Text;
                CutBitDataDel(DtData72);
                int j = 0;
                for (int i = 0; i < GrdCutBit.RowCount - 1; i++)
                {
                    if (Convert.ToDouble(GrdCutBit.Rows[i].Cells[5].Value) > 0)
                    {
                        DRow72 = DtData72.NewRow();
                        DRow72["ReqNo"] = Convert.ToString(com);
                        DRow72["ItemCode"] = Convert.ToString(GrdMaterial.CurrentRow.Cells[0].Value);
                        DRow72["CutBitItemCode"] = Convert.ToString(GrdCutBit.Rows[i].Cells[0].Value);
                        DRow72["Length"] = Convert.ToString(GrdCutBit.Rows[i].Cells[2].Value);
                        DRow72["Width"] = Convert.ToString(GrdCutBit.Rows[i].Cells[3].Value);
                        DRow72["StockQty"] = Convert.ToString(GrdCutBit.Rows[i].Cells[4].Value);
                        DRow72["ReqQty"] = Convert.ToString(GrdCutBit.Rows[i].Cells[5].Value);
                        DRow72["SlNo"] = Convert.ToInt16(j + 1);
                        DRow72["RowNo"] = Convert.ToInt16(GrdMaterial.CurrentCell.RowIndex + 1);
                        DtData72.Rows.Add(DRow72);
                        DtAllocate72 = DtData72;
                        j = j + 1;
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
        private void BtnCutBitOK_Click(object sender, EventArgs e)
        {
            try
            {
                Double ReqQty = Convert.ToDouble(TxtCutBitReqQty.Text);
                Double count = 0.0;
                Double a = 0.0;

                for (int i = 0; i < GrdCutBit.Rows.Count - 1; i++)
                {
                    count = Convert.ToDouble(GrdCutBit.Rows[i].Cells[5].Value);
                    a = a + count;
                }
                TxtCutBitTotalQty.Text = a.ToString();
                if (ReqQty == a)
                {
                    DataTable_CutBit();
                    GrpCutBit.SendToBack();
                    groupBox1.Visible = true;
                    groupBox3.Visible = true;
                    GrpRawMaterial.Visible = true;
                    GrpCutBit.Visible = false;
                }
                else
                {
                    MessageBox.Show("Request and Toatl Quantity Mismatch::" + a, SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    GrdCutBit.CurrentRow.Cells[5].Selected = true;
                }
            Skip:
                return;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void BtnCutBitCancel_Click(object sender, EventArgs e)
        {
            try
            {
                GrdCutBit.Rows.Clear();
                GrpCutBit.SendToBack();
                groupBox1.Visible = true;
                groupBox3.Visible = true;
                GrpRawMaterial.Visible = true;
                GrpCutBit.Visible = false;
                SW.SWRowHeaderNo(GrdCutBit);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdCutBit_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            Double a = 0.0;
            Double count = 0.0;

            for (int i = 0; i < GrdCutBit.Rows.Count - 1; i++)
            {
                count = Convert.ToDouble(GrdCutBit.Rows[i].Cells[5].Value);
                if (count > Convert.ToDouble(GrdCutBit.Rows[i].Cells[4].Value))
                {
                    MessageBox.Show("Req Qty Should not be greater than Stock Qty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    GrdCutBit.Rows[i].Cells[5].Value = "0.00";
                    GrdCutBit.Rows[i].Cells[5].Selected = true;
                    return;
                }
                a = a + count;
            }
            TxtCutBitTotalQty.Text = a.ToString(); 
        }

        private void GrdCutBit_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            Double a = 0.0;
            Double count = 0.0;

            for (int i = 0; i < GrdCutBit.Rows.Count - 1; i++)
            {
                count = Convert.ToDouble(GrdCutBit.Rows[i].Cells[5].Value);
                if (count > Convert.ToDouble(GrdCutBit.Rows[i].Cells[4].Value))
                {
                    MessageBox.Show("Req Qty Should not be greater than Stock Qty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    GrdCutBit.Rows[i].Cells[5].Value = "0.00";
                    GrdCutBit.Rows[i].Cells[5].Selected = true;
                    return;
                }
                a = a + count;
            }
            TxtCutBitTotalQty.Text = a.ToString();
        }

        private void GrdCutBit_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWGridLastColRowGen(GrdCutBit, 0, 13);
            }
          
            if (e.KeyCode == Keys.F2)
            {
                SW.STRowDelete(GrdCutBit);
            }
            if (e.KeyCode == Keys.F3)
            {
                DataGridViewRow DataGrid = new DataGridViewRow();
                GrdCutBit.Rows.Insert(GrdCutBit.CurrentRow.Index, DataGrid);
            }




            SW.SWRowHeaderNo(GrdCutBit);
        }

        private void GrdCutBit_KeyDown_1(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWGridLastColRowGen(GrdCutBit, 0, 13);
            }

            if (e.KeyCode == Keys.F2)
            {
                SW.STRowDelete(GrdCutBit);
            }
            if (e.KeyCode == Keys.F3)
            {
                DataGridViewRow DataGrid = new DataGridViewRow();
                GrdCutBit.Rows.Insert(GrdCutBit.CurrentRow.Index, DataGrid);
            }




            SW.SWRowHeaderNo(GrdCutBit);
        }
    }
}