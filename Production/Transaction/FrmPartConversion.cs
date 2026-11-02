using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Diagnostics;

namespace SWOT_MFG
{
    public partial class FrmPartConversion : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        int IncNo;

        public FrmPartConversion()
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

        private void CodeGen()
        {
            if (!string.IsNullOrEmpty(TxtLocationCode.Text))
            {
                IncNo = SW.SWGetMaxCode("Tbl_PartConvHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                txtEntryNo.Text = "PC" + Convert.ToString(string.Format("{0:D5}", IncNo));
                TxtEntryDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                txtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
            }
        }
        private void CodeGenNew()
        {
            if (!string.IsNullOrEmpty(TxtLocationCode.Text))
            {
                IncNo = SW.SWGetMaxCode("Tbl_PartConvHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                txtEntryNo.Text = "PC" + Convert.ToString(string.Format("{0:D5}", IncNo));

            }
        }

        private void InsertData(string FlagType)
        {

            if (StrAction == "Save")
            {
                CodeGenNew();
            }
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            string com = TxtLocationCode.Text + txtEntryNo.Text + '/' + txtAccYear.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("ConvJobCardNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("Quantity", typeof(string)));
            DtData.Columns.Add(new DataColumn("ConvPartNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("ConvPartName", typeof(string)));
            DtData.Columns.Add(new DataColumn("OperCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("OperName", typeof(string)));
            DtData.Columns.Add(new DataColumn("RetItemCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("RetItemName", typeof(string)));
            DtData.Columns.Add(new DataColumn("BaseOperNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("JobCardNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("Qty", typeof(string)));
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("ConvOperNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("BatchNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));


            for (int i = 0; i < GridGrn.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["EntryNo"] = Convert.ToString(com);
                DRow["JobCardNo"] = Convert.ToString(GridGrn.Rows[i].Cells[0].Value);
                DRow["ConvJobCardNo"] = Convert.ToString(GridGrn.Rows[i].Cells[5].Value);
                DRow["Quantity"] = Convert.ToString(GridGrn.Rows[i].Cells[1].Value);
                DRow["ConvPartNo"] = Convert.ToString(GridGrn.Rows[i].Cells[10].Value);
                DRow["ConvPartName"] = Convert.ToString(GridGrn.Rows[i].Cells[11].Value);
                DRow["OperCode"] = Convert.ToString(GridGrn.Rows[i].Cells[8].Value);
                DRow["OperName"] = Convert.ToString(GridGrn.Rows[i].Cells[9].Value);
                DRow["RetItemCode"] = Convert.ToString(GridGrn.Rows[i].Cells[2].Value);
                DRow["RetItemName"] = Convert.ToString(GridGrn.Rows[i].Cells[3].Value);
                DRow["BaseOperNo"] = Convert.ToString(GridGrn.Rows[i].Cells[4].Value);

                DRow["Qty"] = Convert.ToString(GridGrn.Rows[i].Cells[6].Value);
                DRow["ItemCode"] = Convert.ToString(GridGrn.Rows[i].Cells[7].Value);
                //DRow["ConvOperNo"] = Convert.ToString(GridGrn.Rows[i].Cells[11].Value);
                //DRow["BatchNo"] = Convert.ToString(GridGrn.Rows[i].Cells[0].Value);
                DRow["SINO"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;

            }
            DtInsert = BL.GetPartConv(TxtLocationCode.Text, TxtLocationCode.Text + txtEntryNo.Text + '/' + txtAccYear.Text, TxtEntryDt.Text, txtAccYear.Text, IncNo.ToString(),
                TxtRemarks.Text, DtAllocate, SWOT_MFG.MdlAuto.StrUserName, MdlAuto.StrComputerName, FlagType, TxtPartNo.Text, TxtPartName.Text, CmbStockFrom.Text);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                GridGrn.Rows.Clear();
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Production", "Part Conversion");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                //CodeGen();
                GridGrn.Focus();
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {

                    case "EntryNo":
                        TxtSEntryNo.Text = FrmView.listvar;
                        break;
                    case "PartNo":
                        TxtPartNo.Text = FrmView.listvar;
                        TxtPartName.Text = FrmView.ListSubVar;
                        break;
                    case "SItem":
                        TxtSItemCode.Text = FrmView.listvar;
                        TxtSItemName.Text = FrmView.ListSubVar;
                        break;


                    case "SLocation":
                        TxtSLocCode.Text = FrmView.listvar;
                        TxtSLocName.Text = FrmView.ListSubVar;
                        break;

                    case "Location":
                        GridGrn.Rows.Clear();
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        CodeGen();
                        break;


                    case "Category":
                        int RowCount = 0;
                        if (SW.SWGridCheckReapted(GridGrn, FrmView.listvar, 0))
                        {
                            GridGrn.Rows.Add();
                            RowCount = GridGrn.RowCount;
                            GridGrn.Rows[RowCount - 2].Cells[0].Value = FrmView.listvar;
                            GridGrn.Rows[RowCount - 2].Cells[1].Value = FrmView.ListSubVar;
                            GridGrn.Rows[RowCount - 2].Cells[2].Value = FrmView.ListSubVar1;
                            GridGrn.Rows[RowCount - 2].Cells[3].Value = FrmView.ListSubVar2;
                            GridGrn.Rows[RowCount - 2].Cells[4].Value = FrmView.ListSubVar3;
                            // GridGrn.Rows[RowCount - 2].Cells[3].Selected = true;
                            //GridGrn.CurrentCell = GridGrn.Rows[RowCount - 2].Cells[3];
                        }
                        else
                        {
                            MessageBox.Show("This Part Code Already Exist");
                        }
                        break;

                    case "Material":
                        if (SW.SWGridCheckReapted(GridGrn, FrmView.listvar, 3))
                        {
                            RowCount = GridGrn.RowCount;
                            GridGrn.Rows[RowCount - 2].Cells[8].Value = FrmView.listvar;
                            GridGrn.Rows[RowCount - 2].Cells[9].Value = FrmView.ListSubVar;
                            //string final;
                            //final =Convert.ToString(GridGrn.CurrentRow.Cells[7].Value)+ "-" +FrmView.listvar;
                            GridGrn.Rows[RowCount - 2].Cells[10].Value = FrmView.ListSubVar1;
                            GridGrn.Rows[RowCount - 2].Cells[11].Value = FrmView.ListSubVar2;
                            // flowgrid.CurrentRow.Cells[7].Value = final.ToString();
                        }
                        else
                        {
                            MessageBox.Show("This Operation Code Already Exist");
                        }
                        break;

                    case "Job":
                        if (SW.SWGridCheckReapted(GridGrn, FrmView.listvar, 8))
                        {
                            RowCount = GridGrn.RowCount;
                            GridGrn.Rows[RowCount - 2].Cells[5].Value = FrmView.listvar;
                            // GridGrn.Rows[RowCount - 2].Cells[9].Value = FrmView.ListSubVar;
                            GridGrn.Rows[RowCount - 2].Cells[7].Value = FrmView.ListSubVar;
                            //GridGrn.Rows[RowCount - 2].Cells[11].Value = FrmView.ListSubVar3;
                            //GridGrn.Rows[RowCount - 2].Cells[11].Selected = true;
                            //GridGrn.CurrentCell = GridGrn.Rows[RowCount - 2].Cells[11];
                        }
                        else
                        {
                            MessageBox.Show("This JobCard Already Exist");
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

                    case "Location":
                        SW.SWComSearch("select distinct LocationCode,LocationName from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "SLocation":
                        SW.SWComSearch("select distinct A.LocationCode,B.LocationName from Tbl_PartConvHd A,Tbl_Location B where A.LocationCode = B.LocationCode", "SLocation", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "EntryNo":
                        if (!string.IsNullOrEmpty(TxtSItemCode.Text))
                        {
                            SW.SWComSearch("Select distinct A.EntryNo,A.EntryDate from Tbl_PartConvHd A,Tbl_PartConvDt B where A.EntryNo=B.EntryNo and A.AccYear ='" + MdlAuto.StrAccYear + "' and A.LocationCode = '" + TxtSLocCode.Text + "' and B.ItemCode = '" + TxtSItemCode.Text + "' and A.EntryDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "EntryNo", "A.EntryNo", "A.EntryDate", this, "where", "Entry No", "Entry Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("Select distinct A.EntryNo,A.EntryDate from Tbl_PartConvHd A,Tbl_PartConvDt B where A.EntryNo=B.EntryNo and A.AccYear ='" + MdlAuto.StrAccYear + "' and A.LocationCode = '" + TxtSLocCode.Text + "' and A.EntryDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "EntryNo", "A.EntryNo", "A.EntryDate", this, "where", "Entry No", "Entry Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;

                    //case "Category":
                    //    SW.SWComSearch("select distinct b.JobCardNo,a.PartCode,a.PartName from Tbl_CustPart a,Tbl_JobCardHd b where a.PartCode=b.PartCode", "Category", "b.JobCardNo", "a.PartCode", this, "where", "JobCard No", "Part Code", "Desc", "a.PartName", "Part Name", "", "", "", "", "", "", "", "", "", 0, "");
                    //    break;
                    case "Category":

                        //String a = SW.SWGet_Name("ItemCode", "Tbl_FlowProcessDt", "RetItemCode", TxtPartNo.Text);
                        //TxtPartNo.Text=a;
                        //SW.SWComSearch("select a.SubAssJobCardNo,a.SubItemCode,b.ItemName,b.CustomerPArtNo from ViwJobCard a,Tbl_ItemHd b where a.ItemCode=b.ItemCode and  LocationCode='" + TxtLocationCode.Text + "' and a.itemcode='"+a+"' ", "Category", "a.SubAssJobCardNo", "a.SubItemCode", this, "where", "JobCard No", "Item Code", "Asc", "b.ItemName", "Item Name", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", 0, "");

                        if (CmbStockFrom.Text == "Finished Stock To Part Stock Trans")
                        {
                            SW.SWComSearch("select a.jobcardno,a.Quantity,b.retitemcode,b.retitemname,b.OpNo from (select jobcardno,itemcode,sum(Quantity) as Quantity from Tbl_FinalStock group by jobcardno,itemcode ) as  a,Tbl_FlowProcessDt b where a.ItemCode=b.RetItemCode and a.ItemCode='" + TxtPartNo.Text + "'and a.Quantity>0", "Category", "a.JobCardNo", "a.Quantity", this, "where", "JobCard No", "Qty", "Desc", "b.retitemcode", "Return Item Code", "b.retitemname", "Return Item Name", "b.OpNo", "Operation No", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("select a.jobcardno,a.Quantity,b.retitemcode,b.retitemname,b.OpNo from (select jobcardno,itemcode,sum(Quantity) as Quantity from Tbl_partStock group by jobcardno,itemcode ) as  a,Tbl_FlowProcessDt b where a.ItemCode=b.RetItemCode and a.ItemCode='" + TxtPartNo.Text + "'and a.Quantity>0", "Category", "a.JobCardNo", "a.Quantity", this, "where", "JobCard No", "Qty", "Desc", "b.retitemcode", "Return Item Code", "b.retitemname", "Return Item Name", "b.OpNo", "Operation No", "", "", "", "", "", 0, "");
                        }
                        break;

                    //case "Material":
                    //    SW.SWComSearch("select OperationCode,OperationName from Tbl_Operation", "Material", "OperationCode", "OperationName", this, "", "Operation Code", "Operation Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //    break;
                    case "Material":
                        SW.SWComSearch("select Distinct a.OpCode,b.OperationName,a.RetItemCode,a.RetItemName from Tbl_FlowProcessDt a,Tbl_Operation b where a.OpCode=b.OperationCode and a.ItemCode='" + Convert.ToString(GridGrn.CurrentRow.Cells[7].Value) + "'", "Material", "a.OpCode", "b.OperationName", this, "where", "Operation Code", "Operation Name", "Desc", "a.RetItemCode", "Convertion ItemCode", "a.RetItemName", "Convertion ItemName", "", "", "", "", "", "", "", 0, "");
                        break;


                    case "Job":
                        // SW.SWComSearch("select a.jobcardno,a.Quantity,b.retitemcode,b.retitemname,b.OpNo from Tbl_PartStock a,Tbl_FlowProcessDt b where a.ItemCode=b.RetItemCode and a.ItemCode='" + TxtPartNo.Text + "'and a.Quantity>0 and b.OpNo='" + Convert.ToString(GridGrn.CurrentRow.Cells[7].Value) + "'", "Job", "a.JobCardNo", "a.Quantity", this, "where", "JobCard No", "Qty", "Desc", "b.retitemcode", "Return Item Code", "b.retitemname", "Return Item Name", "b.OpNo", "Operation No", "", "", "", "", "", 0, "");
                        if (CmbStockFrom.Text == "Finished Stock To Part Stock Trans")
                        {
                            SW.SWComSearch(" select a.jobcardno,a.ItemCode,b.CustomerPartNo from Tbl_JobCard a,ViwItemAllDetails b  where a.ItemCode=b.ItemCode and  a.JobCardClose =0 and a.ItemCode='" + TxtPartNo.Text + "'", "Job", "a.JobCardNo", "a.ItemCode", this, "where", "JobCard No", "Item Code", "Desc", "b.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("select a.SubAssJobCardNo,b.ItemCode,b.CustomerPartNo from viwjobcard a,ViwItemAllDetails b  where a.subItemCode=b.ItemCode and  a.JobCardClose =0  ", "Job", "a.SubAssJobCardNo", "b.ItemCode", this, "where", "JobCard No", "Item Code", "Desc", "b.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;

                    case "PartNo":
                        // SW.SWComSearch("select distinct a.ItemCode,a.ItemName from Tbl_ItemHd a,Tbl_PartStock b where a.ItemCode=substring(b.ItemCode,0,len(b.ItemCode)-3) and b.Quantity >0", "PartNo", "a.ItemCode", "a.ItemName", this, "where", "Part No", "Part Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        if (CmbStockFrom.Text == "Finished Stock To Part Stock Trans")
                        {
                            SW.SWComSearch("select distinct a.ItemCode,a.ItemName,a.CustomerPartNo from ViwItemAllDetails a,Tbl_FinalStock b where a.ItemCode=b.ItemCode and b.Quantity >0", "PartNo", "a.ItemCode", "ItemName", this, "where", "Part No", "Part Name", "Desc", "a.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("select distinct a.ItemCode,a.ItemName,c.CustomerPartNo from ViwItemAllDetails a,Tbl_PartStock b,Tbl_FlowProcessDt c where a.ItemCode=b.ItemCode and b.ItemCode=c.RetItemCode and b.Quantity >0", "PartNo", "a.ItemCode", "ItemName", this, "where", "Part No", "Part Name", "Desc", "c.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;

                    case "SerialNo":
                        SW.SWComSearch("select SerialNo,SerialDate,PartNo,PartName from Tbl_PartConvHd where AccYear='" + MdlAuto.StrAccYear + "'", "SerialNo", "SerialNo", "SerialDate", this, "where", "Serial No", "Serial Date", "Desc", "PartNo", "Part No", "PartName", "Part Name", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "SItem":
                        if (!string.IsNullOrEmpty(TxtSEntryNo.Text))
                        {
                            SW.SWComSearch("Select distinct A.ItemCode,B.ItemName from Tbl_PartConvDt A,viwItemAllDetails B,Tbl_PartConvHd C where A.EntryNo=C.EntryNo and A.ItemCode = B.ItemCode and C.AccYear ='" + MdlAuto.StrAccYear + "' and C.LocationCode = '" + TxtSLocCode.Text + "' and C.EntryNo = '" + TxtSEntryNo.Text + "' and C.EntryDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SItem", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("Select distinct A.ItemCode,B.ItemName from Tbl_PartConvDt A,viwItemAllDetails B,Tbl_PartConvHd C where A.EntryNo=C.EntryNo and A.ItemCode = B.ItemCode and C.AccYear ='" + MdlAuto.StrAccYear + "' and C.LocationCode = '" + TxtSLocCode.Text + "' and C.EntryDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SItem", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridGrn_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GridGrn.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("Category");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartConversion");
                    FrmV.Show(this);
                }
                else if (GridGrn.CurrentCell.ColumnIndex == 8)
                {
                    Callsearch("Material");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartConversion");
                    FrmV.Show(this);
                }
                else if (GridGrn.CurrentCell.ColumnIndex == 5)
                {
                    Callsearch("Job");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartConversion");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridGrn_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.Enter)
            {

                e.SuppressKeyPress = true;
                SW.SWGridLastColRowGen(GridGrn, 0, 13);
            }
            //if (StrAction == "New" || StrAction == "ADD" || StrAction == "Edit" || StrAction == "UPDATE")
            //{
            if ((int)e.KeyCode == keyCode)
            {
                if (GridGrn.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("Category");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartConversion");
                    FrmV.Show(this);
                }
                else if (GridGrn.CurrentCell.ColumnIndex == 8)
                {
                    Callsearch("Material");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartConversion");
                    FrmV.Show(this);
                }
                else if (GridGrn.CurrentCell.ColumnIndex == 5)
                {
                    Callsearch("Job");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartConversion");
                    FrmV.Show(this);
                }
            }
            if (e.KeyCode == Keys.F2)
            {
                SW.STRowDelete(GridGrn);
            }

            //}
        }

        private void frmMatOpen_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWGridColor(GridGrn);
                SW.SWRowHeaderNo(GridGrn);
                SW.SWGridColor(GrdViwMatRecon);
                SW.SWRowHeaderNo(GrdViwMatRecon);
                SW.SetFunctionalrights("Production", "Part Conversion");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                //CodeGen();
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                GridGrn.Focus();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridGrn_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            if (GridGrn.CurrentCell.ColumnIndex == 0)
            {
                lblhelp.Visible = true;
            }
            if (GridGrn.CurrentCell.ColumnIndex == 3)
            {
                lblhelp.Visible = true;
            }
            if (GridGrn.CurrentCell.ColumnIndex == 8)
            {
                lblhelp1.Visible = true;
            }
        }

        private void GridGrn_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            if (GridGrn.CurrentCell.ColumnIndex == 0)
            {
                lblhelp.Visible = false;
            }
            if (GridGrn.CurrentCell.ColumnIndex == 3)
            {
                lblhelp.Visible = false;
            }
            if (GridGrn.CurrentCell.ColumnIndex == 8)
            {
                lblhelp1.Visible = false;
            }
        }

        private void GridGrn_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GridGrn);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmItemStkReConcilation_KeyPress(object sender, KeyPressEventArgs e)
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridGrn_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GridGrn);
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
                String FlagType = "";
                if (StrAction == "Save")
                {
                    FlagType = "Insert";
                    InsertData(FlagType);
                }
                else if (StrAction == "Update")
                {
                    FlagType = "Update";
                    InsertData(FlagType);
                }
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
                SW.SetFunctionalrights("Production", "Part Conversion");
                if (MdlAuto.StrAdd == "0")
                {
                    MessageBox.Show("Insert not allow", CompanyName);
                    return;
                }
                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                }
                else
                {
                    StrAction = "Update";
                }
                if (check() == false)
                {
                    MessageBox.Show("shouldn't be Greater then Stock Qty  ", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }

                if (SW.ValidateForm(this))
                {
                    if (SW.SWGridValidate(GridGrn))
                    {
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                            //InsertData();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private bool check()
        {
            bool BoolFlag = true;
            for (int i = 0; i < GridGrn.RowCount - 1; i++)
            {
                double Jqty = Convert.ToDouble(GridGrn.Rows[i].Cells[1].Value);
                double Cqty = Convert.ToDouble(GridGrn.Rows[i].Cells[6].Value);


                if (Cqty > Jqty)
                {
                    BoolFlag = false;
                    GridGrn.Rows[i].Cells[6].Selected = true;
                    break;
                }

            }
            return BoolFlag;
        }
        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("Production", "Part Conversion");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    GridGrn.Rows.Clear();
                    StrAction = "Save";
                    //CodeGen();
                    GridGrn.Focus();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridGrn_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    if (GridGrn.CurrentCell.ColumnIndex == 2 && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            //    {
            //        Callsearch("Item");
            //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartRecon");
            //        FrmV.Show(this);
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        public void DisplayDtTable(String EntryNo)
        {
            try
            {
                GridGrn.Rows.Clear();
                DataSet DS = new DataSet();
                DS = BL.SelectPartConv(EntryNo, "SelectDt", "", "", "", "");
                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    TxtPartNo.Text = DS.Tables[0].Rows[0]["PartNo"].ToString();
                    TxtPartName.Text = DS.Tables[0].Rows[0]["PartName"].ToString();
                    TxtRemarks.Text = DS.Tables[0].Rows[0]["TxtRemarks"].ToString();
                    CmbStockFrom.Text = DS.Tables[0].Rows[0]["CmbStockFrom"].ToString();
                    for (int i = 0; i < row; i++)
                    {


                        GridGrn.Rows.Add();
                        GridGrn.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["JobCardNo"].ToString();
                        GridGrn.Rows[i].Cells[1].Value = DS.Tables[0].Rows[i]["Quantity"].ToString();
                        GridGrn.Rows[i].Cells[10].Value = DS.Tables[0].Rows[i]["ConvPartNo"].ToString();
                        GridGrn.Rows[i].Cells[11].Value = DS.Tables[0].Rows[i]["ConvPartName"].ToString();
                        GridGrn.Rows[i].Cells[8].Value = DS.Tables[0].Rows[i]["OperCode"].ToString();
                        GridGrn.Rows[i].Cells[9].Value = DS.Tables[0].Rows[i]["OperName"].ToString();
                        GridGrn.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["RetItemCode"].ToString();
                        GridGrn.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["RetItemName"].ToString();
                        GridGrn.Rows[i].Cells[4].Value = DS.Tables[0].Rows[i]["BaseOperNo"].ToString();
                        GridGrn.Rows[i].Cells[5].Value = DS.Tables[0].Rows[i]["ConvJobCardNo"].ToString();
                        GridGrn.Rows[i].Cells[6].Value = DS.Tables[0].Rows[i]["Qty"].ToString();
                        GridGrn.Rows[i].Cells[7].Value = DS.Tables[0].Rows[i]["ItemCode"].ToString();
                        //GridGrn.Rows[i].Cells[11].Value = DS.Tables[0].Rows[i]["ConvOperNo"].ToString();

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
            //GrdViwMatRecon.Rows.Clear();
            DataSet DS = new DataSet();
            DS = BL.SelectPartConv(TxtSEntryNo.Text, "Fill", TxtSItemCode.Text, TxtFrom.Text, TxtTo.Text, TxtSLocCode.Text);
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                GrdViwMatRecon.AutoGenerateColumns = false;
                GrdViwMatRecon.DataSource = DS.Tables[0];
                SW.SWRowHeaderNo(GrdViwMatRecon);
            }
            else
            {
                GrdViwMatRecon.AutoGenerateColumns = false;
                GrdViwMatRecon.DataSource = DS.Tables[0];
                GrdViwMatRecon.Refresh();
            }
                //for (int i = 0; i < row; i++)
                //{
                //    GrdViwMatRecon.Rows.Add();
                //    GrdViwMatRecon.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                //    GrdViwMatRecon.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                //    GrdViwMatRecon.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["JobcardNo"].ToString();
                //    GrdViwMatRecon.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["ItemCode"].ToString();
                //    GrdViwMatRecon.Rows[i].Cells[4].Value = SW.SWGet_Name("ItemName", "ViwItemDetails", "ItemCode", DS.Tables[0].Rows[i]["ItemCode"].ToString());//DS.Tables[0].Rows[i]["ItemName"].ToString();
                //    GrdViwMatRecon.Rows[i].Cells[6].Value = DS.Tables[0].Rows[i]["LocationCode"].ToString();
                //}
            
        }

 
        private void TpMatOpen_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TpMatOpen.SelectedTab.Text == "View")
                {
                   // GrdViwMatRecon.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    }
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    BtnSubmit.Enabled = false;
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        GridGrn.Rows.Clear();
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        CodeGen();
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

        private void TxtSEntryNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {


                if (TxtSLocCode.Text != "")
                {

                    Callsearch("EntryNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartConversion");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("LocationCode is must");
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryNo_Enter(object sender, EventArgs e)
        {
            try
            {
                lblEdit.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {


                        if (TxtSLocCode.Text != "")
                        {
                            Callsearch("EntryNo");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartConversion");
                            FrmV.Show(this);
                        }
                        else
                        {
                            MessageBox.Show("LocationCode is must");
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {

                    if (TxtSLocCode.Text != "")
                    {
                        Callsearch("EntryNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartConversion");
                        FrmV.Show(this);
                    }
                    else
                    {
                        MessageBox.Show("LocationCode is must");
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

        private void TxtSEntryNo_Leave(object sender, EventArgs e)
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

        private void TxtSEntryNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                //GrdViwMatRecon.Rows.Clear();
                //if (TxtSEntryNo.Text != "")
                //{
                //    DataSet DS = new DataSet();
                //    DS = BL.ItemStkRecon(FrmView.listvar, "Select","","","","");
                //    int row = DS.Tables[0].Rows.Count;
                //    if (row > 0)
                //    {
                //        for (int i = 0; i < row; i++)
                //        {
                //            GrdViwMatRecon.Rows.Add();
                //            GrdViwMatRecon.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                //            GrdViwMatRecon.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                //            GrdViwMatRecon.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["MainGroupCode"].ToString();
                //            GrdViwMatRecon.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["ItemCode"].ToString();
                //            GrdViwMatRecon.Rows[i].Cells[4].Value = DS.Tables[0].Rows[i]["ItemName"].ToString();
                //        }
                //    }
                //}
                //  FillGrid();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdViwMatRecon_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdViwMatRecon.CurrentRow.Cells[0].Value) != "" || Convert.ToString(GrdViwMatRecon.CurrentRow.Cells[0].Value) != null)
                {
                    if (GrdViwMatRecon.CurrentCell.ColumnIndex == 5)
                    {
                        SW.SetFunctionalrights("Production", "Part Conversion");
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        TxtLocationCode.Text = Convert.ToString(GrdViwMatRecon.CurrentRow.Cells[6].Value);
                        TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                        string sp = Convert.ToString(GrdViwMatRecon.CurrentRow.Cells[0].Value);
                        string[] sps;
                        sps = sp.Split("/".ToCharArray());
                        txtEntryNo.Text = sps[0].ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length));
                        txtAccYear.Text = sps[1];
                        TxtEntryDt.Text = Convert.ToDateTime(GrdViwMatRecon.CurrentRow.Cells[1].Value).ToString("dd/MM/yyyy");
                        DisplayDtTable(Convert.ToString(GrdViwMatRecon.CurrentRow.Cells[0].Value));
                        TpMatOpen.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");
                        TpMatOpen.Focus();
                        BtnSubmit.Enabled = false;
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

        private void GrdViwMatRecon_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdViwMatRecon);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdViwMatRecon_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdViwMatRecon);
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
                TxtSLocCode.Clear();
                TxtSLocName.Clear();
                TxtSItemCode.Clear();
                TxtSItemName.Clear();
                TxtSEntryNo.Clear();
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                FillGrid1();
                TxtSEntryNo.Focus();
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartConversion");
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
                SW.VisibleF1Hlp(TxtSLocName, lblEdit, 0);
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartConversion");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartConversion");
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
            lblEdit.Visible = false;
        }

        private void TxtSLocCode_TextChanged(object sender, EventArgs e)
        {
            //FillGrid();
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

        private void TxtFrom_TextChanged(object sender, EventArgs e)
        {
            //FillGrid();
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

        private void TxtTo_TextChanged(object sender, EventArgs e)
        {
            //FillGrid();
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

        private void TxtSItemName_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSItemName, lblEdit, 0);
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartConversion");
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

        private void TxtSItemName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (!String.IsNullOrEmpty(TxtSLocCode.Text))
                {
                    Callsearch("SItem");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartConversion");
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

        private void TxtSItemName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (!String.IsNullOrEmpty(TxtSLocCode.Text))
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("SItem");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartConversion");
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
            lblEdit.Visible = false;
        }

        private void TxtSItemName_TextChanged(object sender, EventArgs e)
        {
            //FillGrid();
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartConversion");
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
                if (BtnSubmit.Text == "&Submit")
                {
                    LblHp.Visible = true;
                }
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartConversion");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartConversion");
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

        private void FrmPartStkReConcilation_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                e.Cancel = true;
                SW.SetFunctionalrights("Production", "Part Conversion");
                SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            TxtEntryDt.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
        }

        private void DTP1_Validated(object sender, EventArgs e)
        {
            if (TxtEntryDt.Text != "")
            {
                SW.IsDate(TxtEntryDt.Text);
                string date = TxtEntryDt.Text;
                DateTime dStDate = Convert.ToDateTime(date);
            }
        }
        private void FillGrid1()
        {
            //GrdViwMatRecon.Rows.Clear();
            DataSet DS = new DataSet();
            DS = BL.SelectPartConv("", "ShowAll", MdlAuto.StrAccYear, "", "", "");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                GrdViwMatRecon.AutoGenerateColumns = false;
                GrdViwMatRecon.DataSource = DS.Tables[0];
                SW.SWRowHeaderNo(GrdViwMatRecon);
            }
            else
            {
                GrdViwMatRecon.AutoGenerateColumns = false;
                GrdViwMatRecon.DataSource = DS.Tables[0];
                GrdViwMatRecon.Refresh();
            }
                //for (int i = 0; i < row; i++)
                //{
                //    GrdViwMatRecon.Rows.Add();
                //    GrdViwMatRecon.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                //    GrdViwMatRecon.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                //    GrdViwMatRecon.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["JobcardNo"].ToString();
                //    GrdViwMatRecon.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["ItemCode"].ToString();
                //    GrdViwMatRecon.Rows[i].Cells[4].Value = SW.SWGet_Name("ItemName", "ViwItemAllDetails", "ItemCode", DS.Tables[0].Rows[i]["ItemCode"].ToString());//DS.Tables[0].Rows[i]["ItemName"].ToString();
                //    GrdViwMatRecon.Rows[i].Cells[6].Value = DS.Tables[0].Rows[i]["LocationCode"].ToString();
                //}
            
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

        private void button1_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSLocCode.Clear();
                TxtSLocName.Clear();
                TxtSItemCode.Clear();
                TxtSItemName.Clear();
                TxtSEntryNo.Clear();
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                FillGrid1();
                TxtSEntryNo.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtsJobcardno_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Jobcardno");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartRecon");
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

        private void txtsJobcardno_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Jobcardno");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartRecon");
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

        private void txtsJobcardno_DoubleClick(object sender, EventArgs e)
        {



        }

        private void BtnShow_Click(object sender, EventArgs e)
        {

        }


        private void GridGrn_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            //if (GridGrn.CurrentCell.ColumnIndex == 2 || GridGrn.CurrentCell.ColumnIndex == 5)
            //{
            //    jobqty();
            //}
        }

        private void GridGrn_CellValidated(object sender, DataGridViewCellEventArgs e)
        {
            //if (GridGrn.CurrentCell.ColumnIndex == 2 || GridGrn.CurrentCell.ColumnIndex == 5)
            //{
            //    jobqty();
            //}
        }

        private void TxtPartNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("PartNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartConversion");
                    FrmV.Show(this);
                    CodeGen();
                }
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
                if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("PartNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartConversion");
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

        private void TxtPartNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("PartNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartConversion");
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

        private void TxtPartName_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtEntryDt_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtEntryDt);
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
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 

        }
    }
}