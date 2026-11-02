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
    public partial class FrmJobInitiationNote : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        int _intIncNo;
        //SqlConnection Con;

        
        private double EndSlNo;
        string LocType = "",ItemType="";

        DataTable DtData2 = new DataTable();
        int BomCount = 0;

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

        public FrmJobInitiationNote()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void FrmJobInitiationNote_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWLabelColor(this);
                SW.SWGridColor(GrdType);
                SW.SWRowHeaderNo(GrdType);
                SW.SWGridColor(GrdSubAssemply);
                SW.SWRowHeaderNo(GrdSubAssemply);
                SW.SetFunctionalrights("Production", "Job Initiation");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtLocationCode.Focus();
               // FillGrid();


                DtData2 = new DataTable();
                DtData2.Columns.Add("JobIniNo", typeof(String));
                DtData2.Columns.Add("JobCardNo", typeof(String));
                DtData2.Columns.Add("ItemCode", typeof(String));
                DtData2.Columns.Add("MfgLocation", typeof(String));
                DtData2.Columns.Add("BatchNo", typeof(String));
                DtData2.Columns.Add("SerialNo", typeof(String));
                DtData2.Columns.Add("BSlNo", typeof(double));
                DtData2.Columns.Add("SlNo", typeof(int));

                CmbProdType.Enabled = true;
                CmbProdType.Text = "FG";
                CmbSPrdType.Text = "FG";

                TxtFrom.Text = "01/04/" + SW.AccountYear().Substring(0, 4);
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                CmbSPrdType.Text = "FG";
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
                        _intIncNo = SW.SWGetMaxCode("Tbl_JobInitiationHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                        TxtJobInitiationno.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                        TxtJobInitiationDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                        TxtAccyear.Text = Convert.ToString(SW.STGenAccYear().ToString());

                        if (SW.SWValidateDate(Convert.ToDateTime(TxtJobInitiationDate.Text).ToString("MM/dd/yyyy")) == false)
                        {
                            TxtJobInitiationDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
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
                DtDelete = BL.JobInitiationSelect(Type, TxtLocationCode.Text + TxtJobInitiationno.Text + "/" + TxtAccyear.Text,"","","","","","");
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
                DataTable DtAllocateSlNo = new DataTable();


                if (StrAction == "Save")
                {
                    CodeGen();
                }

                string com = TxtLocationCode.Text + TxtJobInitiationno.Text + "/" + TxtAccyear.Text;
                string JobCard = TxtLocationCode.Text + TxtJobCardNo.Text;
                DataRow DRow = null;

                DtData.Columns.Add(new DataColumn("FGCode", typeof(string)));
                DtData.Columns.Add(new DataColumn("JobInitiationNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("SubAssJobCardNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData.Columns.Add(new DataColumn("BOMQty", typeof(string)));
                DtData.Columns.Add(new DataColumn("UOM", typeof(string)));
                DtData.Columns.Add(new DataColumn("MainItemQty", typeof(string)));
                DtData.Columns.Add(new DataColumn("StockQty", typeof(string)));
                DtData.Columns.Add(new DataColumn("JobCardQty", typeof(string)));
                DtData.Columns.Add(new DataColumn("SINO", typeof(int)));
                DtData.Columns.Add(new DataColumn("ReserveQty", typeof(string)));
                DtData.Columns.Add(new DataColumn("EqualItemCode", typeof(string)));
                DtData.Columns.Add(new DataColumn("EqualItemStock", typeof(string)));
                DtData.Columns.Add(new DataColumn("EqualItemQty", typeof(string)));
                DtData.Columns.Add(new DataColumn("MaterialType", typeof(string)));


                DRow = DtData.NewRow();

                for (int i = 0; i < GrdSubAssemply.RowCount - 1; i++)
                {

                    DRow = DtData.NewRow();
                    DRow["JobInitiationNo"] = Convert.ToString(com);
                    DRow["SubAssJobCardNo"] = Convert.ToString(GrdSubAssemply.Rows[i].Cells[0].Value);
                    DRow["FGCode"] = Convert.ToString(GrdSubAssemply.Rows[i].Cells[1].Value);
                    DRow["ItemCode"] = Convert.ToString(GrdSubAssemply.Rows[i].Cells[2].Value);
                    DRow["BOMQty"] = Convert.ToString(GrdSubAssemply.Rows[i].Cells[5].Value);
                    DRow["UOM"] = Convert.ToString(GrdSubAssemply.Rows[i].Cells[7].Value);
                    DRow["JobCardQty"] = Convert.ToString(GrdSubAssemply.Rows[i].Cells[8].Value);
                    DRow["StockQty"] = Convert.ToString(GrdSubAssemply.Rows[i].Cells[6].Value);
                    DRow["SINO"] = Convert.ToInt32(i + 1);
                    DRow["ReserveQty"] = Convert.ToString(GrdSubAssemply.Rows[i].Cells[10].Value);
                    DRow["EqualItemCode"] = Convert.ToString(GrdSubAssemply.Rows[i].Cells[11].Value);
                    DRow["EqualItemStock"] = Convert.ToString(GrdSubAssemply.Rows[i].Cells[13].Value);
                    if (!string.IsNullOrEmpty(Convert.ToString(GrdSubAssemply.Rows[i].Cells[11].Value)))
                    {
                        DRow["EqualItemQty"] = Convert.ToString(GrdSubAssemply.Rows[i].Cells[14].Value);
                    }
                    DRow["MaterialType"] = Convert.ToString(GrdSubAssemply.Rows[i].Cells[15].Value);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }
                DtData2.Rows.Clear();
                DtAllocateSlNo = DtData2;

                DtInsert = BL.GetJobInitiation(com.ToString(), TxtJobInitiationDate.Text,TxtJobInitiationno.Text, TxtAccyear.Text, JobCard.ToString(), TxtJobdate.Text,
                TxtItemCode.Text, TxtGroupcode.Text, TxtUom.Text, TxtJobQty.Text,
                SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), Type, TxtLocationCode.Text, DtAllocate,txtMfgLocation.Text,txtBatchNo.Text,txtStslNo.Text,txtEndSlNo.Text,DtAllocateSlNo,CmbProdType.Text);

                ErrorResult = BL.checkErrorinDatatable(DtInsert);
                if (ErrorResult == "No Error" || ErrorResult == "No Records")
                {
                    MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                    GrdSubAssemply.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    SW.SetFunctionalrights("Production", "Job Initiation");
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    TxtLocationCode.Focus();
                    CmbProdType.Text = "FG";
                    CmbProdType.Enabled = true;
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                   /// FillGrid();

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

                        if (CmbProdType.Text == "FG")
                        {
                            //SW.SWComSearch("Select distinct a.JobCardNo,a.JobCardDate,a.ItemCode,a.ItemName from ViwJobInitiationPnd a,ViwItemApprovals b where a.ItemCode=b.ItemCode  and b.MainGroup='FG' and a.LocationCode = '" + TxtLocationCode.Text + "' and right(a.JobCardNo,9)='" + MdlAuto.StrAccYear + "' ", "JobCard", "a.JobCardNo", "a.JobCardDate", this, "where", "JobCard No", "JobCard Date", "Desc", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "", "", "", "", "", "", "", 0, "");
                            SW.SWComSearch("Select distinct a.JobCardNo,a.JobCardDate,a.ItemCode,a.ItemName,c.CustomerPartNo,c.Uom from ViwJobInitiationPnd a,ViwItemApprovals b,Tbl_ItemHd c where a.ItemCode=b.ItemCode and a.itemCode=c.itemCode and b.MainGroup in ('FG')   and a.LocationCode = '" + TxtLocationCode.Text + "' and right(a.JobCardNo,9)='" + MdlAuto.StrAccYear + "' ", "JobCard", "a.JobCardNo", "a.JobCardDate", this, "where", "JobCard No", "JobCard Date", "Desc", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "c.CustomerPartNo", "Customer PartNo", "c.Uom", "Uom", "", "", "", 0, "");
                            //SW.SWComSearch("Select distinct a.JobCardNo,a.JobCardDate,a.ItemCode,a.ItemName,c.CustomerPartNo from ViwJobInitiationPnd a,ViwItemApprovals b,Tbl_ItemHd c where a.ItemCode=b.ItemCode and a.itemCode=c.itemCode    and a.LocationCode = '" + TxtLocationCode.Text + "' and right(a.JobCardNo,9)='" + MdlAuto.StrAccYear + "' ", "JobCard", "a.JobCardNo", "a.JobCardDate", this, "where", "JobCard No", "JobCard Date", "Desc", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "c.CustomerPartNo", "Customer PartNo", "", "", "", "", "", 0, "");
                        }
                        if (CmbProdType.Text == "TO")
                        {
                            //SW.SWComSearch("Select distinct a.JobCardNo,a.JobCardDate,a.ItemCode,a.ItemName from ViwJobInitiationPnd a,ViwItemApprovals b where a.ItemCode=b.ItemCode  and b.MainGroup='FG' and a.LocationCode = '" + TxtLocationCode.Text + "' and right(a.JobCardNo,9)='" + MdlAuto.StrAccYear + "' ", "JobCard", "a.JobCardNo", "a.JobCardDate", this, "where", "JobCard No", "JobCard Date", "Desc", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "", "", "", "", "", "", "", 0, "");
                            SW.SWComSearch("Select distinct a.JobCardNo,a.JobCardDate,a.ItemCode,a.ItemName,c.CustomerPartNo,c.Uom from ViwJobInitiationPnd a,ViwItemApprovals b,Tbl_ItemHd c where a.ItemCode=b.ItemCode and a.itemCode=c.itemCode and b.MainGroup in ('TO')   and a.LocationCode = '" + TxtLocationCode.Text + "' and right(a.JobCardNo,9)='" + MdlAuto.StrAccYear + "' ", "JobCard", "a.JobCardNo", "a.JobCardDate", this, "where", "JobCard No", "JobCard Date", "Desc", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "c.CustomerPartNo", "Customer PartNo", "c.Uom", "Uom", "", "", "", 0, "");
                            //SW.SWComSearch("Select distinct a.JobCardNo,a.JobCardDate,a.ItemCode,a.ItemName,c.CustomerPartNo from ViwJobInitiationPnd a,ViwItemApprovals b,Tbl_ItemHd c where a.ItemCode=b.ItemCode and a.itemCode=c.itemCode    and a.LocationCode = '" + TxtLocationCode.Text + "' and right(a.JobCardNo,9)='" + MdlAuto.StrAccYear + "' ", "JobCard", "a.JobCardNo", "a.JobCardDate", this, "where", "JobCard No", "JobCard Date", "Desc", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "c.CustomerPartNo", "Customer PartNo", "", "", "", "", "", 0, "");
                        }
                        if(CmbProdType.Text=="Loose") 
                        {
                            SW.SWComSearch("Select distinct a.JobCardNo,a.JobCardDate,a.ItemCode,a.ItemName,c.LocationType,d.CustomerPartNo from ViwJobInitiationPnd a,ViwItemApprovals b,ViwJobCard c, Tbl_ItemHd d where a.ItemCode=b.ItemCode and a.JobCardNo=c.SubAssJobCardNo and  a.ItemCode=c.SubItemCode and a.itemCode=d.itemCode and b.MainGroup Not in ('FG') and a.LocationCode = '" + TxtLocationCode.Text + "' and right(a.JobCardNo,9)='" + MdlAuto.StrAccYear + "'  ", "JobCard", "a.JobCardNo", "a.JobCardDate", this, "where", "JobCard No", "JobCard Date", "Desc", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "c.LocationType", "Location Type", "d.CustomerPartNo", "Customer PartNo", "", "", "", 0, "");
                        }
                        else if (CmbProdType.Text == "NPD")
                        {
                            SW.SWComSearch("Select distinct a.JobCardNo,a.JobCardDate,a.ItemCode,a.ItemName,c.LocationType,d.CustomerPartNo from ViwJobInitiationPnd a,ViwItemApprovals b,ViwJobCard c, Tbl_ItemHd d where a.ItemCode=b.ItemCode and a.JobCardNo=c.SubAssJobCardNo and  a.ItemCode=c.SubItemCode and a.itemCode=d.itemCode and d.NPD='1' and a.LocationCode = '" + TxtLocationCode.Text + "' and right(a.JobCardNo,9)='" + MdlAuto.StrAccYear + "'  ", "JobCard", "a.JobCardNo", "a.JobCardDate", this, "where", "JobCard No", "JobCard Date", "Desc", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "c.LocationType", "Location Type", "d.CustomerPartNo", "Customer PartNo", "", "", "", 0, "");
                        }
                        else if(CmbProdType.Text=="Sub Assembly")
                        {
                            SW.SWComSearch("Select distinct a.JobCardNo,a.JobCardDate,a.ItemCode,a.ItemName,c.LocationType,d.CustomerPartNo from ViwJobInitiationPnd a,ViwItemApprovals b,ViwJobCard c, Tbl_ItemHd d where a.ItemCode=b.ItemCode and a.JobCardNo=c.SubAssJobCardNo and  a.ItemCode=c.SubItemCode and a.itemCode=d.itemCode and b.MainGroup Not in ('FG') and a.LocationCode = '" + TxtLocationCode.Text + "' and right(a.JobCardNo,9)='" + MdlAuto.StrAccYear + "'  ", "JobCard", "a.JobCardNo", "a.JobCardDate", this, "where", "JobCard No", "JobCard Date", "Desc", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "c.LocationType", "Location Type", "d.CustomerPartNo", "Customer PartNo", "", "", "", 0, "");
                        }
                        break;

                    case "JobCardItem":
                        SW.SWComSearch(" Select distinct  from Tbl_JobCard", "JobCard", "JobCardNo", "JobCardDate", this, "", "JobCard No", "JobCard Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Location":
                        String StrSql = "SELECT distinct A.LocationCode , B.LocationName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '"+MdlAuto.StrUserName+"'";
                        SW.SWComSearch(StrSql, "Location", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "JobInitiation":
                        if (TxtSJobCardNo.Text == "" && TxtSItemName.Text == "")
                        {
                            SW.SWComSearch("Select distinct A.JobInitiationNo,A.JobInitiationDate,A.JobCardNo,a.JobCardDate,A.ItemCode,B.ItemName from Tbl_JobInitiationHd A,Tbl_ItemHd B where A.ItemCode=B.ItemCode and A.ProductType = '" + CmbSPrdType.Text + "' and A.JobInitiationDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "JobInitiation", "A.JobInitiationNo", "A.JobInitiationDate", this, "where", "JobInitiation No", "JobInitiation Date", "Desc", "A.JobCardNo", "JobCard No", "a.JobCardDate", "JobCard Date", "A.ItemCode", "Item Code", "B.ItemName", "Item Name", "", "", "", 0, "");
                        }
                        if (TxtSJobCardNo.Text != "" && TxtSItemName.Text != "")
                        {
                            SW.SWComSearch("Select distinct A.JobInitiationNo,A.JobInitiationDate,A.JobCardNo,a.JobCardDate,A.ItemCode,B.ItemName from Tbl_JobInitiationHd A,Tbl_ItemHd B where A.ItemCode=B.ItemCode and A.JobCardNo = '" + TxtSJobCardNo.Text + "' and A.ProductType = '" + CmbSPrdType.Text + "' and A.ItemCode = '" + TxtSItemName.Text + "' and A.JobInitiationDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "JobInitiation", "A.JobInitiationNo", "A.JobInitiationDate", this, "where", "JobInitiation No", "JobInitiation Date", "Desc", "A.JobCardNo", "JobCard No", "a.JobCardDate", "JobCard Date", "A.ItemCode", "Item Code", "B.ItemName", "Item Name", "", "", "", 0, "");
                        }
                        if (TxtSJobCardNo.Text != "" && TxtSItemName.Text == "")
                        {
                            SW.SWComSearch("Select distinct A.JobInitiationNo,A.JobInitiationDate,A.JobCardNo,a.JobCardDate,A.ItemCode,B.ItemName from Tbl_JobInitiationHd A,Tbl_ItemHd B where A.ItemCode=B.ItemCode and A.JobCardNo = '" + TxtSJobCardNo.Text + "' and A.ProductType = '" + CmbSPrdType.Text + "' and A.JobInitiationDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "JobInitiation", "A.JobInitiationNo", "A.JobInitiationDate", this, "where", "JobInitiation No", "JobInitiation Date", "Desc", "A.JobCardNo", "JobCard No","a.JobCardDate", "JobCard Date", "A.ItemCode", "Item Code", "B.ItemName", "Item Name", "", "", "", 0, "");
                        }
                        if (TxtSJobCardNo.Text == "" && TxtSItemName.Text != "")
                        {
                            SW.SWComSearch("Select distinct A.JobInitiationNo,A.JobInitiationDate,A.JobCardNo,a.JobCardDate,A.ItemCode,B.ItemName from Tbl_JobInitiationHd A,Tbl_ItemHd B where A.ItemCode=B.ItemCode and A.ProductType = '" + CmbSPrdType.Text + "' and A.ItemCode = '" + TxtSItemName.Text + "' and A.JobInitiationDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "JobInitiation", "A.JobInitiationNo", "A.JobInitiationDate", this, "where", "JobInitiation No", "JobInitiation Date", "Desc", "A.JobCardNo", "JobCard No", "a.JobCardDate", "JobCard Date", "A.ItemCode", "Item Code", "B.ItemName", "Item Name", "", "", "", 0, "");
                        }
                        break;

                    case "SJobCard":
                        if (TxtSJobInitiation.Text == "" && TxtSItemName.Text == "")
                        {
                            SW.SWComSearch("Select distinct A.JobCardNo,a.JobCardDate,A.ItemCode,B.ItemName from Tbl_JobInitiationHd A,Tbl_ItemHd B where A.ItemCode=B.ItemCode and A.ProductType = '" + CmbSPrdType.Text + "' and A.JobInitiationDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SJobCard", "A.JobCardNo", "A.JobCardDate", this, "where", "JobCard No", "JobCard Date", "Desc","A.ItemCode","Item Code","B.ItemName", "Item Name","", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtSJobInitiation.Text != "" && TxtSItemName.Text == "")
                        {
                            SW.SWComSearch("Select distinct A.JobCardNo,a.JobCardDAte,A.ItemCode,B.ItemName from Tbl_JobInitiationHd A,Tbl_ItemHd B where A.ItemCode=B.ItemCode and A.JobInitiationNo = '" + TxtSJobInitiation.Text + "' and A.ProductType = '" + CmbSPrdType.Text + "' and A.JobInitiationDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SJobCard", "A.JobCardNo", "A.JobCardDate", this, "where", "JobCard No", "JobCard Date", "Desc","A.ItemCode","Item Code","B.ItemName", "Item Name","", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtSJobInitiation.Text == "" && TxtSItemName.Text != "")
                        {
                            SW.SWComSearch("Select distinct A.JobCardNo,a.JobCardDAte,A.ItemCode,B.ItemName from Tbl_JobInitiationHd A,Tbl_ItemHd B where A.ItemCode=B.ItemCode and A.ItemCode = '" + TxtSItemName.Text + "' and A.ProductType = '" + CmbSPrdType.Text + "' and A.JobInitiationDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SJobCard", "A.JobCardNo", "A.JobCardDate", this, "where", "JobCard No", "JobCard Date", "Desc", "A.ItemCode", "Item Code", "B.ItemName", "Item Name", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtSJobInitiation.Text != "" && TxtSItemName.Text != "")
                        {
                            SW.SWComSearch("Select distinct A.JobCardNo,a.JobCardDate,A.ItemCode,B.ItemName from Tbl_JobInitiationHd A,Tbl_ItemHd B where A.ItemCode=B.ItemCode and A.JobInitiationNo = '" + TxtSJobInitiation.Text + "' and A.ItemCode = '" + TxtSItemName.Text + "' and A.ProductType = '" + CmbSPrdType.Text + "' and A.JobInitiationDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SJobCard", "A.JobCardNo", "A.JobCardDate", this, "where", "JobCard No", "JobCard Date", "Desc", "A.ItemCode", "Item Code", "B.ItemName", "Item Name", "", "", "", "", "", "", "", 0, "");
                        }
                        break;

                    case "SItem":
                        if (TxtSJobInitiation.Text == "" && TxtSJobCardNo.Text == "")
                        {
                            SW.SWComSearch("Select distinct A.ItemCode,B.ItemName,b.CustomerPartNo from Tbl_JobInitiationHd A,Tbl_ItemHd B where A.ItemCode=B.ItemCode and A.ProductType = '" + CmbSPrdType.Text + "' and A.JobInitiationDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SItem", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtSJobInitiation.Text != "" && TxtSJobCardNo.Text == "")
                        {
                            SW.SWComSearch("Select distinct A.ItemCode,B.ItemName,b.CustomerPartNo from Tbl_JobInitiationHd A,Tbl_ItemHd B where A.ItemCode=B.ItemCode and A.JobInitiationNo = '" + TxtSJobInitiation.Text + "' and A.ProductType = '" + CmbSPrdType.Text + "' and A.JobInitiationDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SItem", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtSJobInitiation.Text == "" && TxtSJobCardNo.Text != "")
                        {
                            SW.SWComSearch("Select distinct A.ItemCode,B.ItemName,b.CustomerPartNo from Tbl_JobInitiationHd A,Tbl_ItemHd B where A.ItemCode=B.ItemCode and A.JobCardNo = '" + TxtSJobCardNo.Text + "' and A.ProductType = '" + CmbSPrdType.Text + "' and A.JobInitiationDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SItem", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtSJobInitiation.Text != "" && TxtSJobCardNo.Text != "")
                        {
                            SW.SWComSearch("Select distinct A.ItemCode,B.ItemName,b.CustomerPartNo from Tbl_JobInitiationHd A,Tbl_ItemHd B where A.ItemCode=B.ItemCode and A.JobInitiationNo = '" + TxtSJobInitiation.Text + "' and A.JobCardNo = '" + TxtSJobCardNo.Text + "' and A.ProductType = '" + CmbSPrdType.Text + "' and A.JobInitiationDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SItem", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;
                    case "SLocation":
                        SW.SWComSearch("Select distinct A.LocationCode,B.LocationName from Tbl_JobInitiationHd A,Tbl_Location B where A.LocationCode = B.LocationCode", "SLocation", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "EqualItem":
                        int RevNo = Convert.ToInt32(SW.SWGet_NameTwo("BomRevisionNo", "ViwJobcard", "SubAssJobCardNo", Convert.ToString(GrdSubAssemply.CurrentRow.Cells[0].Value), "SubItemCode", Convert.ToString(GrdSubAssemply.CurrentRow.Cells[1].Value)));
                       // SW.SWComSearch("Select distinct A.AlterMaterialCode,A.AlterMaterialName,a.Quantity from Tbl_BOMAlternateRev A   where  a.PartCode='" + Convert.ToString(GrdSubAssemply.CurrentRow.Cells[1].Value) + "' and  a.MaterialCode='" + Convert.ToString(GrdSubAssemply.CurrentRow.Cells[2].Value) + "'  and a.RevNo="+ RevNo.ToString() +" ", "EqualItem", "A.AlterMaterialCode", "A.AlterMaterialName", this, "where", "Equal ItemCode", "Equal ItemName", "Asc", "a.Quantity", "Quantity", "", "", "", "", "", "", "", "", "", 0, "");
                        SW.SWComSearch("Select distinct A.AlterMaterialCode,A.AlterMaterialName,a.Quantity from Tbl_BOMAlternateRev A   where  a.PartCode='" + Convert.ToString(GrdSubAssemply.CurrentRow.Cells[1].Value) + "' and  a.MaterialCode='" + Convert.ToString(GrdSubAssemply.CurrentRow.Cells[2].Value) + "' and a.RevNo='" + RevNo + "' ", "EqualItem", "A.AlterMaterialCode", "A.AlterMaterialName", this, "where", "Equal ItemCode", "Equal ItemName", "Asc", "a.Quantity", "Quantity", "", "", "", "", "", "", "", "", "", 0, "");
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
                    case "JobInitiation":
                        TxtSJobInitiation.Text = FrmView.listvar;
                        break;

                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        TxtJobCardNo.Focus();
                        txtMfgLocation.Text = "";
                        txtMfgLocation.Text = SW.SWGet_Name("MfgPreFix", "Tbl_MfgLocation", "MfgCode", TxtLocationCode.Text);
                        txtBatchNo.Text = DateTime.Now.Year + "" + string.Format("{0:D2}", DateTime.Now.Month);
                        CmbProdType.Text = "FG";
                        CmbProdType.Enabled = true;
                        break;

                    case "SLocation":
                        TxtSLocCode.Text = FrmView.listvar;


                        TxtSLocation.Text = FrmView.ListSubVar;
                        break;

                    case "JobCard":
                        TxtJobCardNo.Text = FrmView.listvar.Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length));
                        TxtJobdate.Text = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                        TxtItemCode.Text = FrmView.ListSubVar1;
                        TxtCustomerPartNo.Text = SW.SWGet_Name("CustomerPartNo", "Tbl_itemhd", "ItemCode", TxtItemCode.Text);
                        TxtItemName.Text = FrmView.ListSubVar2;
                        TxtUom.Text = FrmView.ListSubVar4;
                        LocType = "";
                        DataTable DTCall = BL.JobInitiationSelect("JobCardCallSearch", TxtLocationCode.Text + TxtJobCardNo.Text,"","","","","","");
                        if (DTCall.Rows.Count > 0)
                        {
                            TxtJobQty.Text = DTCall.Rows[0]["TotalQty"].ToString();
                            TxtUom.Text = DTCall.Rows[0]["Uom"].ToString();
                            TxtGroupcode.Text = DTCall.Rows[0]["GroupCode"].ToString();
                            TxtGroupname.Text = DTCall.Rows[0]["GroupName"].ToString();
                            TxtJobQty.Text = DTCall.Rows[0]["TotalQty"].ToString();
                            LocType = DTCall.Rows[0]["LocationType"].ToString();
                        }

                        string SLNoStatus = SW.SWGet_Name("SerialNoApplicable", "ViwItemApprovals", "ItemCode", TxtItemCode.Text);
                        if (SLNoStatus == "No")
                        {
                            txtMfgLocation.Text = "";
                            txtBatchNo.Text = "";
                        }
                        SubAssemblyFillGrid();
                        break;

                    case "SJobCard":
                        TxtSJobCardNo.Text = FrmView.listvar;
                        break;

                    case "SItem":
                        //TxtSItemCode.Text = FrmView.listvar;
                        TxtSItemName.Text = FrmView.listvar;
                        break;
                    case "EqualItem":
                        int RowCount = GrdSubAssemply.RowCount, RevNo;
                        double Norms = 0.0000, JCQty = 0.00, AlternateQty = 0.0000, SQTY = 0.0000;
                        double MNorms=0.0000,Mjcqty=0.000,MQty=0.000;


                        if ((GrdSubAssemply.CurrentCell.RowIndex + 1) == RowCount)
                        {

                            GrdSubAssemply.Rows.Add();
                            RowCount = GrdSubAssemply.RowCount;
                            GrdSubAssemply.Rows[RowCount - 2].Cells[11].Value = FrmView.listvar;
                            GrdSubAssemply.Rows[RowCount - 2].Cells[12].Value = FrmView.ListSubVar;
                            string JobcardType = SW.SWGet_Name("JobCardType", "Tbl_JobCard", "JobCardNo", TxtLocationCode.Text + TxtJobCardNo.Text);
                            if (JobcardType == "Labour")
                            {
                                GrdSubAssemply.Rows[RowCount - 2].Cells[13].Value = SW.SWGet_SumQtyTwo("Quantity", "Tbl_CustItemStock", "LocationCode", TxtLocationCode.Text, "ItemCode", FrmView.listvar);
                            }
                            else
                            {
                                GrdSubAssemply.Rows[RowCount - 2].Cells[13].Value = SW.SWGet_SumQtyTwo("Quantity", "Tbl_PartStock", "LocationCode", TxtLocationCode.Text, "ItemCode", FrmView.listvar);
                            }
                            SQTY = Convert.ToDouble(GrdSubAssemply.Rows[RowCount - 2].Cells[13].Value);
                            JCQty = Convert.ToDouble(SW.SWGet_NameTwo("JobCardQty", "ViwJobcard", "SubAssJobCardNo", Convert.ToString(GrdSubAssemply.Rows[RowCount - 2].Cells[0].Value), "SubItemCode", Convert.ToString(GrdSubAssemply.Rows[RowCount - 2].Cells[1].Value)));
                            RevNo = Convert.ToInt32(SW.SWGet_NameTwo("BomRevisionNo", "ViwJobcard", "SubAssJobCardNo", Convert.ToString(GrdSubAssemply.Rows[RowCount - 2].Cells[0].Value), "SubItemCode", Convert.ToString(GrdSubAssemply.Rows[RowCount - 2].Cells[1].Value)));
                            Norms = Convert.ToDouble(SW.SWGet_NameThree("Quantity", "Tbl_BOMAlternateRev", "PartCode", Convert.ToString(GrdSubAssemply.Rows[RowCount - 2].Cells[1].Value), "MaterialCode", Convert.ToString(GrdSubAssemply.Rows[RowCount - 2].Cells[2].Value), "AlterMaterialCode", Convert.ToString(GrdSubAssemply.Rows[RowCount - 2].Cells[11].Value)));
                            MNorms = Convert.ToDouble(GrdSubAssemply.CurrentRow.Cells[5].Value) / Convert.ToDouble(TxtJobQty.Text);
                            MQty = (Convert.ToDouble(GrdSubAssemply.CurrentRow.Cells[8].Value) / MNorms);
                            Mjcqty = Convert.ToDouble(TxtJobQty.Text);
                            double NCPB = 1;
                            NCPB = Convert.ToDouble(SW.SWGet_NameThree("NCPB", "Tbl_BOMAlternateRev", "PartCode", Convert.ToString(GrdSubAssemply.Rows[RowCount - 2].Cells[1].Value), "MaterialCode", Convert.ToString(GrdSubAssemply.Rows[RowCount - 2].Cells[2].Value), "AlterMaterialCode", Convert.ToString(GrdSubAssemply.Rows[RowCount - 2].Cells[11].Value)));
                            if (NCPB == 0)
                            {
                                if (JCQty == 0) { JCQty = Convert.ToDouble(Mjcqty); }

                                AlternateQty = Mjcqty * Norms;

                            }
                            else
                            {

                                AlternateQty = Mjcqty / NCPB;

                            }
                            GrdSubAssemply.Rows[RowCount - 2].Cells[14].Value = AlternateQty.ToString();
                           // GrdSubAssemply.Rows[RowCount - 2].Cells[14].ReadOnly = true;
                            //GrdSubAssemply.Rows[RowCount - 2].Cells[7].Value = "0.0";
                            //GrdSubAssemply.Rows[RowCount - 2].Cells[13].Selected = true;
                            GrdSubAssemply.CurrentCell = GrdSubAssemply.Rows[RowCount - 2].Cells[13];
                           // GrdSubAssemply.CurrentRow.Cells[8].ReadOnly = true;
                            
                        }
                        else
                        {

                            RowCount = GrdSubAssemply.RowCount;
                            GrdSubAssemply.CurrentRow.Cells[11].Value = FrmView.listvar;
                            GrdSubAssemply.CurrentRow.Cells[12].Value = FrmView.ListSubVar;
                            string JobcardType = SW.SWGet_Name("JobCardType", "Tbl_JobCard", "JobCardNo", TxtLocationCode.Text + TxtJobCardNo.Text);
                            if (JobcardType == "Labour")
                            {
                                GrdSubAssemply.CurrentRow.Cells[13].Value = SW.SWGet_SumQtyTwo("Quantity", "Tbl_CustItemStock", "LocationCode", TxtLocationCode.Text, "ItemCode", FrmView.listvar);
                            }
                            else
                            {
                                GrdSubAssemply.CurrentRow.Cells[13].Value = SW.SWGet_SumQtyTwo("Quantity", "Tbl_ItemStock", "LocationCode", TxtLocationCode.Text, "ItemCode", FrmView.listvar);
                            }
                            //GrdSubAssemply.CurrentRow.Cells[12].Value = SW.SWGet_SumQtyTwo("Quantity", "Tbl_PartStock", "LocationCode", TxtLocationCode.Text, "ItemCode", FrmView.listvar);
                            SQTY = Convert.ToDouble(GrdSubAssemply.Rows[RowCount - 2].Cells[13].Value);
                            JCQty = Convert.ToDouble(SW.SWGet_NameTwo("JobCardQty", "ViwJobcard", "SubAssJobCardNo", Convert.ToString(GrdSubAssemply.CurrentRow.Cells[0].Value), "SubItemCode", Convert.ToString(GrdSubAssemply.CurrentRow.Cells[1].Value)));
                            if (JCQty == 0) { JCQty = Convert.ToDouble(TxtJobQty.Text); }
                            RevNo = Convert.ToInt32(SW.SWGet_NameTwo("BomRevisionNo", "ViwJobcard", "SubAssJobCardNo", Convert.ToString(GrdSubAssemply.CurrentRow.Cells[0].Value), "SubItemCode", Convert.ToString(GrdSubAssemply.CurrentRow.Cells[1].Value)));
                            Norms = Convert.ToDouble(SW.SWGet_NameFour("Quantity", "Tbl_BOMAlternateRev", "PartCode", Convert.ToString(GrdSubAssemply.CurrentRow.Cells[1].Value), "MaterialCode", Convert.ToString(GrdSubAssemply.CurrentRow.Cells[2].Value), "AlterMaterialCode", Convert.ToString(GrdSubAssemply.CurrentRow.Cells[11].Value), "RevNo", Convert.ToString(RevNo)));
                            MNorms = Convert.ToDouble(GrdSubAssemply.CurrentRow.Cells[5].Value) / Convert.ToDouble(TxtJobQty.Text);
                            MQty = (Convert.ToDouble(GrdSubAssemply.CurrentRow.Cells[8].Value) / MNorms);
                            
                           //////////sharmi///////uma////////////Mjcqty= Convert.ToDouble(TxtJobQty.Text)-MQty;

                            Mjcqty= Convert.ToDouble(TxtJobQty.Text);
                            double NCPB = 1;                           
                            NCPB = Convert.ToDouble(SW.SWGet_NameThree("NCPB", "Tbl_BOMAlternateRev", "PartCode", Convert.ToString(GrdSubAssemply.CurrentRow.Cells[1].Value), "MaterialCode", Convert.ToString(GrdSubAssemply.CurrentRow.Cells[2].Value), "AlterMaterialCode", Convert.ToString(GrdSubAssemply.Rows[RowCount - 2].Cells[11].Value)));
                            if (NCPB == 0)
                            {
                                if (JCQty == 0) { JCQty = Mjcqty; }
                                AlternateQty = Mjcqty * Norms;

                            }
                            else
                            {


                                AlternateQty = Mjcqty / NCPB;

                            }
                            GrdSubAssemply.CurrentRow.Cells[14].Value = AlternateQty.ToString();
                            //sharmi
                          //  GrdSubAssemply.CurrentRow.Cells[13].ReadOnly = true;
                            //GrdSubAssemply.CurrentRow.Cells[7].Value = "0.00";
                            //GrdSubAssemply.CurrentRow.Cells[12].Selected = true;
                            GrdSubAssemply.CurrentCell = GrdSubAssemply.Rows[RowCount - 2].Cells[13];
                            //GrdSubAssemply.CurrentRow.Cells[7].ReadOnly = true;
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobInitiation");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobInitiation");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobInitiation");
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
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobInitiation");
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
                DataTable dt = BL.JobInitiationSelect("SelectDt", JobInitiationNo,"","","","","","");
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                       
                        GrdSubAssemply.Rows.Add();
                        GrdSubAssemply.Rows[i].Cells[0].Value = dt.Rows[i]["SubAssJobCardNo"].ToString();
                        GrdSubAssemply.Rows[i].Cells[1].Value = dt.Rows[i]["FGCode"].ToString();
                        GrdSubAssemply.Rows[i].Cells[2].Value = dt.Rows[i]["ItemCode"].ToString();
                        GrdSubAssemply.Rows[i].Cells[3].Value = SW.SWGet_Name("CustomerPartNo", "Tbl_itemhd", "ItemCode", dt.Rows[i]["ItemCode"].ToString());
                        GrdSubAssemply.Rows[i].Cells[4].Value = dt.Rows[i]["ItemName"].ToString();
                        GrdSubAssemply.Rows[i].Cells[5].Value = dt.Rows[i]["BOMQty"].ToString();
                        GrdSubAssemply.Rows[i].Cells[6].Value = dt.Rows[i]["StockQty"].ToString();
                        GrdSubAssemply.Rows[i].Cells[7].Value = dt.Rows[i]["UOM"].ToString();
                        GrdSubAssemply.Rows[i].Cells[8].Value = dt.Rows[i]["JobCardQty"].ToString();
                       // GrdSubAssemply.Rows[i].Cells[7].Value = dt.Rows[i]["MainItemQty"].ToString();
                        
                        
                      //  GrdSubAssemply.Rows[i].Cells[8].Value = dt.Rows[i]["JobCardQty"].ToString();
                        GrdSubAssemply.Rows[i].Cells[10].Value = dt.Rows[i]["ReserveQty"].ToString();
                        GrdSubAssemply.Rows[i].Cells[11].Value = dt.Rows[i]["EqualItemCode"].ToString();
                        GrdSubAssemply.Rows[i].Cells[12].Value = SW.SWGet_Name("AlterMaterialName", "Tbl_BOMAlternateItem", "AlterMaterialCode", dt.Rows[i]["EqualItemCode"].ToString());
                        GrdSubAssemply.Rows[i].Cells[13].Value = dt.Rows[i]["EqualItemStock"].ToString();
                        GrdSubAssemply.Rows[i].Cells[14].Value = dt.Rows[i]["EqualItemQty"].ToString();
                        if (Convert.ToDouble(GrdSubAssemply.Rows[i].Cells[5].Value) > Convert.ToDouble(GrdSubAssemply.Rows[i].Cells[6].Value))
                        {
                            GrdSubAssemply.Rows[i].Cells[6].Style.BackColor = Color.Red;
                        }
                        GrdSubAssemply.Rows[i].Cells[15].Value = dt.Rows[i]["MaterialType"].ToString();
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
                DT = BL.JobInitiationSelect("Select", JobInitiationNo,"","","","","","");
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
                        TxtCustomerPartNo.Text = SW.SWGet_Name("CustomerPartNo", "Tbl_itemhd", "ItemCode", TxtItemCode.Text);
                        TxtItemName.Text = DT.Rows[i]["ItemName"].ToString();
                        TxtGroupcode.Text = DT.Rows[i]["GroupCode"].ToString();
                        TxtGroupname.Text = DT.Rows[i]["GroupName"].ToString();
                        TxtUom.Text = DT.Rows[i]["Uom"].ToString();
                        TxtJobQty.Text = DT.Rows[i]["JobCardQty"].ToString();
                        txtMfgLocation.Text = DT.Rows[i]["MfgLocation"].ToString();
                        txtBatchNo.Text = DT.Rows[i]["BatchNo"].ToString();
                        txtStslNo.Text = DT.Rows[i]["StartNo"].ToString();
                        txtEndSlNo.Text = DT.Rows[i]["EndNo"].ToString();
                        CmbProdType.Text = DT.Rows[i]["ProductType"].ToString();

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

                e.Handled = true;

                //int keyascii = 0;
                //keyascii = Convert.ToInt32(e.KeyChar);
                //if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                //{
                //    if (SW.SWDateChar(keyascii) != 0)
                //    {
                //        e.Handled = true;
                //        SW.SWDate(keyascii, TxtJobInitiationDate);
                //    }
                //    else
                //    {
                //        e.Handled = true;
                //    }

                //    {
                //        e.Handled = false;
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

        private void FrmJobInitiationNote_KeyPress(object sender, KeyPressEventArgs e)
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobInitiation");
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
                        if (SW.ChkRepeatData("Tbl_JobInitiationHd", "JobInitiationNo", TxtLocationCode.Text + TxtJobInitiationno.Text + "/" + TxtAccyear.Text) == false)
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
                e.Handled = true;
                //SW.SWNumeric(TxtJobQty.Text, e);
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

        private void FrmJobInitiationNote_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Production", "Job Initiation");
                if (e.CloseReason == CloseReason.TaskManagerClosing)
                {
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

      

    

        private void TxtSJobInitiation_TextChanged(object sender, EventArgs e)
        {
            try
            {
                //GrdType.Rows.Clear();
                //DataTable DT = new DataTable();
                //DT = BL.JobInitiationSelect("Select", TxtSJobInitiation.Text);
                //for (int i = 0; i < DT.Rows.Count; i++)
                //{
                //    GrdType.Rows.Add();
                //    GrdType.Rows[i].Cells[0].Value = DT.Rows[i]["JobInitiationNo"].ToString();
                //    GrdType.Rows[i].Cells[1].Value = Convert.ToDateTime(DT.Rows[i]["JobInitiationDate"]).ToString("dd/MM/yyyy");
                //    GrdType.Rows[i].Cells[2].Value = DT.Rows[i]["ItemCode"].ToString();
                //    GrdType.Rows[i].Cells[3].Value = DT.Rows[i]["ItemName"].ToString();
                //    GrdType.Rows[i].Cells[4].Value = DT.Rows[i]["LocationCode"].ToString();
                //    GrdType.Rows[i].Cells[5].Value = DT.Rows[i]["LocationName"].ToString();
                //    GrdType.Rows[i].Cells[8].Value = DT.Rows[i]["JobCardNo"].ToString();
                //}
                FillGrid();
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
                //GrdType.Rows.Clear();
                DataTable DT = new DataTable();
                DT = BL.JobInitiationSelect("FillGrid",TxtSJobInitiation.Text,CmbSPrdType.Text,TxtSJobCardNo.Text,TxtSItemName.Text,TxtSLocCode.Text,TxtFrom.Text,TxtTo.Text);
                if (DT.Rows.Count > 0)
                {
                    GrdType.DataSource = DT;
                    SW.SWRowHeaderNo(GrdType);
                }
                else
                {
                    GrdType.DataSource = DT;
                    GrdType.Refresh();
                }
                /*for (int i = 0; i < DT.Rows.Count; i++)
                {
                    GrdType.Rows.Add();
                    GrdType.Rows[i].Cells[0].Value = DT.Rows[i]["JobInitiationNo"].ToString();
                    GrdType.Rows[i].Cells[1].Value = Convert.ToDateTime(DT.Rows[i]["JobInitiationDate"]).ToString("dd/MM/yyyy");
                    GrdType.Rows[i].Cells[2].Value = DT.Rows[i]["ItemCode"].ToString();
                    GrdType.Rows[i].Cells[3].Value = DT.Rows[i]["ItemName"].ToString();
                    GrdType.Rows[i].Cells[4].Value = DT.Rows[i]["LocationCode"].ToString();
                    GrdType.Rows[i].Cells[5].Value = DT.Rows[i]["LocationName"].ToString();
                    GrdType.Rows[i].Cells[8].Value = DT.Rows[i]["JobCardNo"].ToString();
                }*/
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmJobInitiationNote_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsSales", "Parent", "JobIni", "MenuName", "Update", "Count", "2", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsSales", "Parent", "JobIni", "MenuName", "Delete", "Count", "2", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp1 == "")
                {
                    MdlAuto.StrDelete = "0";
                }
                else
                {
                    MdlAuto.StrDelete = "1";
                }
                BtnSubmit.Enabled = true;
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
                if (Convert.ToString(GrdType.CurrentRow.Cells[2].Value) != "")
                {
                    if (GrdType.CurrentCell.ColumnIndex == 0)
                    {
                        SW.SetFunctionalrights("Production", "Job Initiation");
                        //FrmJobInitiationNote_Activated("", e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        TxtLocationCode.Text = Convert.ToString(GrdType.CurrentRow.Cells[7].Value);
                        TxtLocationName.Text = Convert.ToString(GrdType.CurrentRow.Cells[8].Value);
                        string spJobInitNo = Convert.ToString(GrdType.CurrentRow.Cells[2].Value);
                        string[] spsjobInit;
                        spsjobInit = spJobInitNo.Split("/".ToCharArray());
                        TxtJobInitiationno.Text = spsjobInit[0].ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length));
                        TxtAccyear.Text = spsjobInit[1].ToString();


                        DisplayHeaderTable(Convert.ToString(GrdType.CurrentRow.Cells[2].Value), "Select");
                        DisplayDtTable(Convert.ToString(GrdType.CurrentRow.Cells[2].Value));
                        TbJobInitiation.SelectedTab = Add;
                        TxtJobCardNo.Focus();

                         CmbProdType.Enabled = false;
                    

                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdType.CurrentCell.ColumnIndex == 1)
                    {
                        SW.SetFunctionalrights("Production", "Job Initiation");
                        SW.SWFormButtonStatus(this, "Delete");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }
                        if (SW.ChkReverseData("This JobInitiation No", "Tbl_MatReqDt", "JobCardNo", Convert.ToString(GrdType.CurrentRow.Cells[4].Value), "", "", "Material Reqution"))
                        {
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.JobInitiationSelect("Delete", Convert.ToString(GrdType.CurrentRow.Cells[2].Value),"","","","","","");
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
                Callsearch("JobInitiation");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobInitiation");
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
                    Callsearch("JobInitiation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobInitiation");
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
                    Callsearch("JobInitiation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobInitiation");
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

                TxtSJobCardNo.Clear();
                TxtSJobInitiation.Clear();
                TxtSItemCode.Clear();
                TxtSItemName.Clear();
                TxtSLocCode.Clear();
                TxtSLocation.Clear();

                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                //CmbSPrdType.Text = "FG";

               // GrdType.Rows.Clear();
                DataTable DT = new DataTable();
                DT = BL.JobInitiationSelect("FillGrid", TxtSJobInitiation.Text, CmbSPrdType.Text, TxtSJobCardNo.Text, TxtSItemCode.Text, "BtnShowAll", TxtFrom.Text, TxtTo.Text);

                if (DT.Rows.Count > 0)
                {
                    GrdType.DataSource = DT;
                    SW.SWRowHeaderNo(GrdType);
                }
                else
                {
                    GrdType.DataSource = DT;
                    GrdType.Refresh();
                }
                //if (DT.Rows.Count > 0)
                //{
                //    GrdType.DataSource = DT;
                //}
                /*for (int i = 0; i < DT.Rows.Count; i++)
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
                TxtSJobInitiation.Focus();*/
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
                DataTable DTSubAssEQItem = new DataTable();
                DataTable DTStk = new DataTable();
                double StkQty;

                BL.JobInitiationSelectMrp("Delete", "", "", 0, "", "");
                if (TxtJobQty.Text == "")
                {
                    TxtJobQty.Text = "0.0";
                }

                // DTMainAssembly = BL.JobInitiationSelectMrp("FillMainAssembly", TxtJobInitiationno.Text, TxtItemCode.Text, Convert.ToDouble(TxtJobQty.Text), "");
                // DTSubAssembly1 = BL.JobInitiationSelectMrp("FillSubAssembly", TxtLocationCode.Text + "" + TxtJobCardNo.Text, "", 0, "");




                DTMainAssembly = BL.JobInitiationSelectMrp("FillMainAssembly", TxtLocationCode.Text + "" + TxtJobCardNo.Text, TxtItemCode.Text, Convert.ToDouble(TxtJobQty.Text), "", "");
                DTSubAssembly1 = BL.JobInitiationSelectMrp("FillSubAssembly", TxtLocationCode.Text + "" + TxtJobCardNo.Text, "", Convert.ToDouble(TxtJobQty.Text), "", "");

                for (int i = 0; i < DTSubAssembly1.Rows.Count; i++)
                {
                    //  BL.JobInitiationSelectMrp("SubAssembly", TxtJobInitiationno.Text, DTSubAssembly1.Rows[i]["ItemCode"].ToString(), Convert.ToDouble(DTSubAssembly1.Rows[i]["JobCardQty"]), DTSubAssembly1.Rows[i]["SubAssJobCardNo"].ToString());
                    BL.JobInitiationSelectMrp("JobSubAssembly", TxtJobInitiationno.Text, DTSubAssembly1.Rows[i]["ItemCode"].ToString(), Convert.ToDouble(DTSubAssembly1.Rows[i]["JobCardQty"]), DTSubAssembly1.Rows[i]["SubAssJobCardNo"].ToString(), Convert.ToString(DTSubAssembly1.Rows[i]["MaterialType"]));
                }
        

                GrdSubAssemply.Rows.Clear();
                for (int i = 0; i < DTMainAssembly.Rows.Count; i++)
                {
                    String jobcardno, SubAssJobCardNo, Assitemcode;
                    Assitemcode = DTMainAssembly.Rows[i]["ItemCode"].ToString();
                    jobcardno = SW.SWGet_NameTwo("JobCardNo", "Tbl_jobcarddt", "JobCardNo", TxtLocationCode.Text + "" + TxtJobCardNo.Text, "itemcode", Assitemcode);
                    SubAssJobCardNo = SW.SWGet_NameTwo("SubAssJobCardNo", "Tbl_jobcarddt", "JobCardNo", TxtLocationCode.Text + "" + TxtJobCardNo.Text, "itemcode", Assitemcode);
                    GrdSubAssemply.Rows.Add();
                    if(jobcardno != "")
                    {
                        GrdSubAssemply.Rows[i].Cells[0].Value = SubAssJobCardNo;

                    }
                    else
                    {
                    GrdSubAssemply.Rows[i].Cells[0].Value = TxtLocationCode.Text + "" + TxtJobCardNo.Text;
                    }
                    GrdSubAssemply.Rows[i].Cells[1].Value = TxtItemCode.Text;
                    GrdSubAssemply.Rows[i].Cells[2].Value = DTMainAssembly.Rows[i]["ItemCode"].ToString();
                    GrdSubAssemply.Rows[i].Cells[3].Value = SW.SWGetTblFld("CustomerPartNo", "ViwItemDetails", "ItemCode", DTMainAssembly.Rows[i]["ItemCode"].ToString(), "", "", "", "");
                    GrdSubAssemply.Rows[i].Cells[4].Value = SW.SWGetTblFld("ItemName", "ViwItemDetails", "ItemCode", DTMainAssembly.Rows[i]["ItemCode"].ToString(), "", "", "", "");
                    GrdSubAssemply.Rows[i].Cells[5].Value = DTMainAssembly.Rows[i]["Qty"].ToString();
                    GrdSubAssemply.Rows[i].Cells[6].Value = "0.0";
                    GrdSubAssemply.Rows[i].Cells[8].Value = DTMainAssembly.Rows[i]["Qty"].ToString();
                    GrdSubAssemply.Rows[i].Cells[10].Value = "0.0";
                    //GrdSubAssemply.Rows[i].Cells[11].Value = DTMainAssembly.Rows[i]["AlterMaterialCode"].ToString();
                   // GrdSubAssemply.Rows[i].Cells[12].Value = DTMainAssembly.Rows[i]["AlterMaterialName"].ToString();
                    GrdSubAssemply.Rows[i].Cells[14].Value = "0.0";
                    GrdSubAssemply.Rows[i].Cells[15].Value = DTMainAssembly.Rows[i]["MaterialType"].ToString();
                    StkQty = 0;
                    string JobCardType = SW.SWGet_Name("JobCardType", "Tbl_JobCard", "JobCardNo", TxtLocationCode.Text + TxtJobCardNo.Text);
                    //string JobCardType = SW.SWGet_Name("JobCardType", "Tbl_JobCard", "JobCardNo", DTMainAssembly.Rows[i]["ItemCode"].ToString());
                    string custcode = SW.SWGet_Name("custcode", "Tbl_JobCard", "JobCardNo", TxtLocationCode.Text + TxtJobCardNo.Text);
                String MATTYPE = SW.SWGet_NameTwo("MaterialType", "Tbl_BOMDt", "PartCode", TxtItemCode.Text, "MaterialCode", DTMainAssembly.Rows[i]["ItemCode"].ToString());

                    DTStk = BL.MatReqselect("MainStock", DTMainAssembly.Rows[i]["ItemCode"].ToString(), TxtLocationCode.Text, "", DTMainAssembly.Rows[i]["ItemCode"].ToString(), DTMainAssembly.Rows[i]["MaterialType"].ToString(), JobCardType, custcode);
                    if (DTStk.Rows.Count > 0)
                    {
                        if (DTStk.Rows[0]["Qty"] == DBNull.Value)
                        {
                            StkQty = 0;
                        }
                        else
                        {
                            StkQty = Convert.ToDouble(DTStk.Rows[0]["Qty"].ToString());
                        }
                    }
                    GrdSubAssemply.Rows[i].Cells[6].Value = StkQty.ToString();


                    GrdSubAssemply.Rows[i].Cells[7].Value = DTMainAssembly.Rows[i]["UOM"].ToString();

                    StkQty = 0;
                    DTStk.Rows.Clear();
                    DTStk = BL.MatReqselect("ReserveStock", DTMainAssembly.Rows[i]["ItemCode"].ToString(), TxtLocationCode.Text, "", DTMainAssembly.Rows[i]["ItemCode"].ToString(), "", "", "");
                    if (DTStk.Rows.Count > 0)
                    {
                        if (DTStk.Rows[0]["Qty"] == DBNull.Value)
                        {
                            StkQty = 0;
                        }
                        else
                        {
                            StkQty = Convert.ToDouble(DTStk.Rows[0]["Qty"].ToString());
                        }
                    }
                    GrdSubAssemply.Rows[i].Cells[10].Value = StkQty.ToString();


                    string JobRevNo = SW.SWGet_Name("BomRevisionNo", "ViwJobCard", "SubAssJobCardNo", TxtLocationCode.Text + TxtJobCardNo.Text);
                    Double s = Convert.ToDouble(SW.SWGet_NameThree("NCPB", "tbl_bomrev", "PartCode", Convert.ToString(GrdSubAssemply.Rows[i].Cells[1].Value), "MaterialCode", Convert.ToString(GrdSubAssemply.Rows[i].Cells[2].Value), "RevNo", JobRevNo));
                    if (s != 0.00)
                    {
                        Double JobQty = Convert.ToDouble(GrdSubAssemply.Rows[i].Cells[5].Value);
                        GrdSubAssemply.Rows[i].Cells[5].Value = Math.Round(JobQty / s, 6).ToString();
                        GrdSubAssemply.Rows[i].Cells[8].Value = Math.Round(JobQty / s, 6).ToString();
                    }

                    //Double s = Convert.ToDouble(SW.SWGet_NameTwo("NCPB", "Tbl_BomDt", "PartCode", Convert.ToString(GrdSubAssemply.Rows[i].Cells[1].Value), "MaterialCode",Convert.ToString(GrdSubAssemply.Rows[i].Cells[2].Value)));
                    //if (s != 0.00)
                    //{
                    //    Double JobQty = Convert.ToDouble(GrdSubAssemply.Rows[i].Cells[4].Value);
                    //    GrdSubAssemply.Rows[i].Cells[4].Value = Math.Ceiling(JobQty / s).ToString();
                    //    GrdSubAssemply.Rows[i].Cells[7].Value = Math.Ceiling(JobQty / s).ToString();
                    //}
                    if (Convert.ToDouble(GrdSubAssemply.Rows[i].Cells[5].Value) > Convert.ToDouble(GrdSubAssemply.Rows[i].Cells[6].Value))
                    {
                        GrdSubAssemply.Rows[i].Cells[6].Style.BackColor = Color.Red;
                    }
                }

                DTSubAssembly = BL.JobInitiationSelectMrp("FillSubAssembly2", "", "", 0, "", "");

                int RowCount = 0;


                //if (LocType != "Subcontractor")
                //{

                for (int i = 0; i < DTSubAssembly.Rows.Count; i++)
                {

                    RowCount = GrdSubAssemply.Rows.Count;
                    GrdSubAssemply.Rows.Add();
                    GrdSubAssemply.Rows[RowCount - 1].Cells[0].Value = DTSubAssembly.Rows[i]["JobCardNo"].ToString();
                    GrdSubAssemply.Rows[RowCount - 1].Cells[1].Value = DTSubAssembly.Rows[i]["AssCode"].ToString();
                    GrdSubAssemply.Rows[RowCount - 1].Cells[2].Value = DTSubAssembly.Rows[i]["PartCode"].ToString();
                    GrdSubAssemply.Rows[RowCount - 1].Cells[4].Value = SW.SWGetTblFld("ItemName", "ViwItemDetails", "ItemCode", DTSubAssembly.Rows[i]["PartCode"].ToString(), "", "", "", "");
                    GrdSubAssemply.Rows[RowCount - 1].Cells[5].Value = DTSubAssembly.Rows[i]["PQty"].ToString();
                    //  GrdSubAssemply.Rows[RowCount - 1].Cells[6].Value = SW.SWGetTblFld("Uom", "Tbl_ItemHd", "ItemCode", DTSubAssEQItem.Rows[i]["GrdItemCode"].ToString(), "", "", "", "");
                    GrdSubAssemply.Rows[RowCount - 1].Cells[6].Value = "0.0";
                    GrdSubAssemply.Rows[RowCount - 1].Cells[10].Value = "0.0";
                    GrdSubAssemply.Rows[RowCount - 1].Cells[14].Value = "0.0";
                    GrdSubAssemply.Rows[RowCount - 1].Cells[8].Value = DTSubAssembly.Rows[i]["PQty"].ToString();
               

                    string JobCardType = SW.SWGet_Name("JobCardType", "Tbl_JobCard", "JobCardNo", TxtLocationCode.Text + TxtJobCardNo.Text);
                    //string JobCardType = SW.SWGet_Name("JobCardType", "Tbl_JobCard", "JobCardNo", DTMainAssembly.Rows[i]["ItemCode"].ToString());
                    string custcode = SW.SWGet_Name("custcode", "Tbl_JobCard", "JobCardNo", TxtLocationCode.Text + TxtJobCardNo.Text);
                    string JobRevNo = SW.SWGet_Name("BomRevisionNo", "ViwJobCard", "SubAssJobCardNo", TxtLocationCode.Text + TxtJobCardNo.Text);
                    //String S = (SW.SWGet_NameThree("MaterialType", "tbl_bomrev", "PartCode", DTSubAssembly.Rows[i]["AssCode"].ToString(), "MaterialCode", DTSubAssembly.Rows[i]["PartCode"].ToString(), "RevNo", JobRevNo));
                    String S = (SW.SWGet_NameTwo("MaterialType", "tbl_bomrev", "PartCode", DTSubAssembly.Rows[i]["AssCode"].ToString(), "MaterialCode", DTSubAssembly.Rows[i]["PartCode"].ToString()));
                    GrdSubAssemply.Rows[RowCount - 1].Cells[15].Value = S.ToString();// DTSubAssembly.Rows[i]["MaterialType"].ToString();
                    //GrdSubAssemply.Rows[i].Cells[15].Value = S.ToString();
                    //GrdSubAssemply.Rows[i].Cells[15].Value = DTMainAssembly.Rows[i]["MaterialType"].ToString();
                    StkQty = 0;
                    DTStk.Rows.Clear();
                    DTStk = BL.MatReqselect("MainStock", DTSubAssembly.Rows[i]["PartCode"].ToString(), TxtLocationCode.Text, "", DTSubAssembly.Rows[i]["PartCode"].ToString(), S, JobCardType, custcode);
                    if (DTStk.Rows.Count > 0)
                    {
                        if (DTStk.Rows[0]["Qty"] == DBNull.Value)
                        {
                            StkQty = 0;
                        }
                        else
                        {
                            StkQty = Convert.ToDouble(DTStk.Rows[0]["Qty"].ToString());
                        }
                    }
                    GrdSubAssemply.Rows[RowCount - 1].Cells[6].Value = StkQty.ToString();

                    GrdSubAssemply.Rows[RowCount - 1].Cells[7].Value = SW.SWGetTblFld("Uom", "Tbl_ItemHd", "ItemCode", DTSubAssembly.Rows[i]["PartCode"].ToString(), "", "", "", "");
                    if (Convert.ToDouble(GrdSubAssemply.Rows[RowCount - 1].Cells[5].Value) > Convert.ToDouble(GrdSubAssemply.Rows[RowCount - 1].Cells[6].Value))
                    {
                        GrdSubAssemply.Rows[RowCount - 1].Cells[6].Style.BackColor = Color.Red;
                    }


                    StkQty = 0;
                    DTStk.Rows.Clear();
                    DTStk = BL.MatReqselect("ReserveStock", DTSubAssembly.Rows[i]["PartCode"].ToString(), TxtLocationCode.Text, "", DTSubAssembly.Rows[i]["PartCode"].ToString(), "", "", "");
                    if (DTStk.Rows.Count > 0)
                    {
                        if (DTStk.Rows[0]["Qty"] == DBNull.Value)
                        {
                            StkQty = 0;
                        }
                        else
                        {
                            StkQty = Convert.ToDouble(DTStk.Rows[0]["Qty"].ToString());
                        }
                    }
                    GrdSubAssemply.Rows[RowCount - 1].Cells[10].Value = StkQty.ToString();

                }
                //   }

                if (LocType == "Subcontractor")
                {

                    string RevNo = SW.SWGet_Name("BomRevisionNo", "ViwJobCard", "SubAssJobCardNo", Convert.ToString(TxtLocationCode.Text + "" + TxtJobCardNo.Text));
                    BomCount = SW.ChkRecordsTwo("Tbl_BOMRev", "PartCode", TxtItemCode.Text, "Revno", RevNo);
                    ItemType = SW.SWGet_Name("ItemType", "Tbl_JobCard", "JobCardNo", Convert.ToString(TxtLocationCode.Text + "" + TxtJobCardNo.Text));

                    if (ItemType == "Material" && BomCount > 1)
                    {

                        DTSubAssEQItem = BL.JobInitiationSelectMrp("SAEQItem", "", TxtItemCode.Text, Convert.ToDouble(TxtJobQty.Text), "", "");
                        if (DTSubAssEQItem.Rows.Count > 0)
                        {
                            for (int i = 0; i < DTSubAssEQItem.Rows.Count; i++)
                            {
                                RowCount = GrdSubAssemply.Rows.Count;
                                GrdSubAssemply.Rows.Add();
                                GrdSubAssemply.Rows[RowCount - 1].Cells[0].Value = TxtLocationCode.Text + TxtJobCardNo.Text;
                                GrdSubAssemply.Rows[RowCount - 1].Cells[1].Value = TxtItemCode.Text;
                                GrdSubAssemply.Rows[RowCount - 1].Cells[2].Value = DTSubAssEQItem.Rows[i]["GrdItemCode"].ToString();
                                GrdSubAssemply.Rows[RowCount - 1].Cells[4].Value = SW.SWGetTblFld("ItemName", "ViwItemDetails", "ItemCode", DTSubAssEQItem.Rows[i]["GrdItemCode"].ToString(), "", "", "", "");
                                GrdSubAssemply.Rows[RowCount - 1].Cells[5].Value = DTSubAssEQItem.Rows[i]["BomQty"].ToString();
                                GrdSubAssemply.Rows[RowCount - 1].Cells[7].Value = SW.SWGetTblFld("Uom", "Tbl_ItemHd", "ItemCode", DTSubAssEQItem.Rows[i]["GrdItemCode"].ToString(), "", "", "", "");
                                GrdSubAssemply.Rows[RowCount - 1].Cells[6].Value = "0.0";
                                GrdSubAssemply.Rows[RowCount - 1].Cells[10].Value = "0.0";
                                GrdSubAssemply.Rows[RowCount - 1].Cells[14].Value = "0.0";
                            }
                        }


                        if (LocType == "Subcontractor" && ItemType == "Material" && BomCount != GrdSubAssemply.Rows.Count - 1)
                        {

                            MessageBox.Show("Delete Second Level of First Level Item", SW.strCompanyName);
                            return;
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
       
        private bool ChkQtyValidationOld()
        {
            bool ChkQtyValidation = true;
            for (int i = 0; i < GrdSubAssemply.Rows.Count - 1; i++)
            {
                double JCQty = 0, BomQty = 0, EqualQty = 0;
                string Itemcode = Convert.ToString(GrdSubAssemply.Rows[i].Cells[2].Value);
                JCQty = Convert.ToDouble(GrdSubAssemply.Rows[i].Cells[8].Value);
                BomQty = Convert.ToDouble(GrdSubAssemply.Rows[i].Cells[5].Value);
                EqualQty = Convert.ToDouble(GrdSubAssemply.Rows[i].Cells[14].Value);

                if (string.IsNullOrEmpty(Itemcode.ToString()) || BomQty == 0)
                {
                    MessageBox.Show("Check ItemCode and BOM Qty");
                    ChkQtyValidation = false;
                    break;
                }

                if (!string.IsNullOrEmpty(Convert.ToString(GrdSubAssemply.Rows[i].Cells[11].Value)))
                {
                    if (EqualQty == 0)
                    {
                        MessageBox.Show("This Item --> " + Convert.ToString(GrdSubAssemply.Rows[i].Cells[4].Value) + "" + "  --> " + "EqualentItem Qty Should Be Must", SW.strCompanyName);
                        ChkQtyValidation = false;
                        break;
                    }
                }
                if (Math.Round(BomQty, 4) - (Math.Round(JCQty, 4) + Math.Round(EqualQty, 4)) != 0)
                {

                    MessageBox.Show("This Item --> " + Convert.ToString(GrdSubAssemply.Rows[i].Cells[4].Value) + "" + "--> " + "Mainitem Qty and EqualItem Qty Mismatched", SW.strCompanyName);
                    ChkQtyValidation = false;
                    break;
                }

                if (EqualQty > 0 && string.IsNullOrEmpty(Convert.ToString(GrdSubAssemply.Rows[i].Cells[11].Value)))
                {
                    MessageBox.Show("This Item --> " + Convert.ToString(GrdSubAssemply.Rows[i].Cells[4].Value) + "" + "--> " + "Equalent Item Should Be must ! ", SW.strCompanyName);
                    ChkQtyValidation = false;
                    break;
                }


            }
            return ChkQtyValidation;

        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {


                  if (ChkQtyValidationNew() == false)
                    {
                        return;
                    }
                 
                
                if (BtnSubmit.Text == "&Submit")
                {
                        StrAction = "Save";

                        if (LocType == "Subcontractor" && ItemType=="Material" && BomCount!= GrdSubAssemply.Rows.Count-1)
                        {

                            MessageBox.Show("Delete Second Level of First Level Item", SW.strCompanyName);
                            return;
                        }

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
                        if (SW.SWGridValidate(GrdSubAssemply))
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
                SW.SetFunctionalrights("Production", "Job Initiation");
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    GrdSubAssemply.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    TxtLocationCode.Focus();
                    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    }
                    CmbSPrdType.Text = "FG";
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                    ///  FillGrid();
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
                    //GrdSubAssemply.Rows.Clear();
                    //SW.SWCntrlsClear(this);
                    //StrAction = "Save";
                    //BtnSubmit.Text = "&Submit";

                    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    }
                    CmbSPrdType.Text = "FG";
                    FillGrid();
                }
                if (StrAction == "Cancel")
                {
                    GrdSubAssemply.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    TxtLocationCode.Focus();
                    TxtFrom.Text = "01/04/" + SW.AccountYear().Substring(0, 4);
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    CmbSPrdType.Text = "FG";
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobInitiation");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobInitiation");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobInitiation");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobInitiation");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobInitiation");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobInitiation");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobInitiation");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobInitiation");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobInitiation");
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
           
            else if (e.KeyCode == Keys.F2)
            {
                if (LocType == "Subcontractor")
                {
                    string ItemType = SW.SWGet_NameTwo("ItemType", "ViwItemType", "ItemCode", TxtItemCode.Text, "", "");
                    if (BomCount>1)
                    {
                        SW.STRowDelete(GrdSubAssemply);
                    }
                }
                
            }
            if ((int)e.KeyCode == keyCode)
            {
                int RevNo = Convert.ToInt32(SW.SWGet_NameTwo("BomRevisionNo", "ViwJobcard", "SubAssJobCardNo", Convert.ToString(GrdSubAssemply.CurrentRow.Cells[0].Value), "SubItemCode", Convert.ToString(GrdSubAssemply.CurrentRow.Cells[1].Value)));
                string BomItem = SW.SWGet_NameTwo("PartCode", "Tbl_BomRev", "PartCode", Convert.ToString(GrdSubAssemply.CurrentRow.Cells[2].Value), "RevNo", RevNo.ToString());
                //if (string.IsNullOrEmpty(BomItem))
                //{
                    if (GrdSubAssemply.CurrentCell.ColumnIndex == 11)
                    {
                        Callsearch("EqualItem");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobInitiation");
                        FrmV.Show(this);
                    }
                //}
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

                    JobSerialNo();
                    
                    String DtChKQty = SW.SWGetTblFld("JobCardQty", "ViwJobInitiationPnd", "JobCardNo", TxtLocationCode.Text + TxtJobCardNo.Text, "", "", "", "");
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
            else if (BtnSubmit.Text == "&Update")
            {
                JobSerialNoUpdate();
            }
        }


        private void JobSerialNo()
        {
            if (BtnSubmit.Text == "&Submit")
            {


                string SlStatus = SW.SWGet_Name("SerialNoApplicable", "ViwItemApprovals", "ItemCode", TxtItemCode.Text);


                if (SlStatus == "Yes")
                {

                    DataTable Dt = new DataTable();

                    if (TxtJobQty.Text == "")
                    {
                        TxtJobQty.Text = "0.0";
                    }


                    string SubGroup = SW.SWGet_Name("SubGroup", "ViwItem", "ItemCode", TxtItemCode.Text);

                    if (Convert.ToDouble(TxtJobQty.Text) > 0 && txtBatchNo.Text != "" && txtMfgLocation.Text != "")
                    {

                        double JobQty = Convert.ToDouble(TxtJobQty.Text);

                        if (txtStslNo.Text == "")
                        {
                            Dt = BL.JobInitiationSlNo("StartNo", TxtLocationCode.Text, TxtItemCode.Text, txtMfgLocation.Text, txtBatchNo.Text, SubGroup, 0, 0, "");
                            if (Dt.Rows.Count > 0)
                            {
                                txtStslNo.Text = Dt.Rows[0]["SlNo"].ToString();
                                double StNo = Convert.ToDouble(txtStslNo.Text);
                                double EndingNo = Convert.ToDouble(FindEndOfSlNo(StNo, JobQty));
                                txtEndSlNo.Clear();
                                txtEndSlNo.Text = EndingNo.ToString();
                            }
                        }

                        else
                        {
                            double StNo = Convert.ToDouble(txtStslNo.Text);
                            double EndingNo = Convert.ToDouble(FindEndOfSlNo(StNo, JobQty));
                            txtEndSlNo.Clear();
                            txtEndSlNo.Text = EndingNo.ToString();
                        }

                    }

                }

            }
        }



        private void JobSerialNoUpdate()
        {

            string SlStatus = SW.SWGet_Name("SerialNoApplicable", "ViwItemApprovals", "ItemCode", TxtItemCode.Text);


            if (SlStatus == "Yes")
            {

                DataTable Dt = new DataTable();

                if (TxtJobQty.Text == "")
                {
                    TxtJobQty.Text = "0.0";
                }



                if (Convert.ToDouble(TxtJobQty.Text) > 0 && txtStslNo.Text != "")
                {
                    double StNo = Convert.ToDouble(txtStslNo.Text);
                    double JobQty = Convert.ToDouble(TxtJobQty.Text);
                    double EndingNo = Convert.ToDouble(FindEndOfSlNo(StNo, JobQty));
                    txtEndSlNo.Text = EndingNo.ToString();

                }
            }

        }


        private double FindEndOfSlNo(double StNo, double Count)
        {
            if (StNo > 0 & Count > 0)
            {
                EndSlNo = StNo + (Count - 1);
                return EndSlNo;
            }
            return EndSlNo;
        }

        private void txtMfgLocation_TextChanged(object sender, EventArgs e)
        {
            JobSerialNo();
        }

        private void txtBatchNo_TextChanged(object sender, EventArgs e)
        {
            JobSerialNo();
        }

        private void txtMfgLocation_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void txtEndSlNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void txtStslNo_KeyPress(object sender, KeyPressEventArgs e)
        {
           e.Handled = true;
        }


        private bool ChkSlNo(string Type)
        {
            bool ChkSlNo = true;
            
            string ItemSubGroup = SW.SWGet_Name("SubGroup", "Tbl_ItemHd", "ItemCode", TxtItemCode.Text);
            DataTable DTSlchk = new DataTable();
            DTSlchk = BL.JobInitiationSlNo(Type, TxtLocationCode.Text, TxtItemCode.Text, txtMfgLocation.Text, txtBatchNo.Text, ItemSubGroup, Convert.ToDouble(txtStslNo.Text), Convert.ToDouble(txtEndSlNo.Text),TxtLocationCode.Text+""+TxtJobInitiationno.Text+"/"+TxtAccyear.Text);
            if (DTSlchk.Rows.Count > 0)
            {
                if (DTSlchk.Rows[0]["SlNoCount"] != DBNull.Value)
                {
                    int SlCount = Convert.ToInt16(DTSlchk.Rows[0]["SlNoCount"]);
                    if (SlCount > 0)
                    {
                        ChkSlNo = false;
                       
                    }
                }
            }
            return ChkSlNo;
        
        }

        private void txtStslNo_KeyDown(object sender, KeyEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (TxtJobCardNo.Text != "" || TxtJobQty.Text != "")
                {
                    JobSerialNo();
                }
            }
            else if (BtnSubmit.Text == "&Update")
            {
                JobSerialNoUpdate();
            }
        }

        private void txtStslNo_Validated(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (TxtJobCardNo.Text != "" || TxtJobQty.Text != "")
                {
                    JobSerialNo();
                }
            }
            else if (BtnSubmit.Text == "&Update")
            {
                JobSerialNoUpdate();
            }
        }

        private void TxtSJobCardNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SJobCard");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobInitiation");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSJobCardNo_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSJobCardNo,label25,0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSJobCardNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SJobCard");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobInitiation");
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

        private void TxtSJobCardNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SJobCard");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobInitiation");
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

        private void TxtSJobCardNo_Leave(object sender, EventArgs e)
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

        private void TxtSJobCardNo_TextChanged(object sender, EventArgs e)
        {
            FillGrid();
        }

        private void TxtSItemName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SItem");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobInitiation");
                FrmV.ShowDialog(this);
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
                SW.VisibleF1Hlp(TxtSItemName, label25, 0);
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
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SItem");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobInitiation");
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

        private void TxtSItemName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SItem");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobInitiation");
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

        private void TxtSItemName_Leave(object sender, EventArgs e)
        {
            label25.Visible = false;
        }

        private void TxtSItemName_TextChanged(object sender, EventArgs e)
        {
            FillGrid();
        }


        private void CmbSPrdType_SelectedIndexChanged(object sender, EventArgs e)
        {
            FillGrid();
        }

        private void TxtFrom_KeyDown(object sender, KeyEventArgs e)
        {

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

        private void TxtFrom_TextChanged(object sender, EventArgs e)
        {
            FillGrid();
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
            FillGrid();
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

        private void TxtSLocation_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SLocation");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobInitiation");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSLocation_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSLocation, label25, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSLocation_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobInitiation");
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

        private void TxtSLocation_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobInitiation");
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

        private void TxtSLocation_Leave(object sender, EventArgs e)
        {
            label25.Visible = false;
        }

        private void TxtSLocation_TextChanged(object sender, EventArgs e)
        {
            FillGrid();
        }

        private void TxtJobQty_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            TxtSJobCardNo.Clear();
            TxtSJobInitiation.Clear();
            TxtSItemCode.Clear();
            TxtSItemName.Clear();
            TxtSLocCode.Clear();
            TxtSLocation.Clear();
            TxtLocationCode.Clear();
            FillGrid();
        }

        private void CmbProdType_SelectedIndexChanged(object sender, EventArgs e)
        {
            GrdSubAssemply.Rows.Clear();
        }

        private void GrdType_Sorted(object sender, EventArgs e)
        {
            SW.SWRowHeaderNo(GrdType);
        }

        private void GrdSubAssemply_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
               // if (GrdSubAssemply.CurrentCell.ColumnIndex == 10 && LocType == "Inhouse")
                if (GrdSubAssemply.CurrentCell.ColumnIndex == 11)
                {

                    int RevNo = Convert.ToInt32(SW.SWGet_NameTwo("BomRevisionNo", "ViwJobcard", "SubAssJobCardNo", Convert.ToString(GrdSubAssemply.CurrentRow.Cells[0].Value), "SubItemCode", Convert.ToString(GrdSubAssemply.CurrentRow.Cells[1].Value)));
                    string BomItem = SW.SWGet_NameTwo("PartCode", "Tbl_BomRev", "PartCode", Convert.ToString(GrdSubAssemply.CurrentRow.Cells[2].Value), "RevNo", RevNo.ToString());
                    ///if (string.IsNullOrEmpty(BomItem))
                   // {
                        Callsearch("EqualItem");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobInitiation");
                        FrmV.Show(this);
                    }
                //}
            }
            catch (Exception ex)
            {   
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSubAssemply_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            {
              //  if (GrdSubAssemply.CurrentCell.ColumnIndex == 10 && LocType == "Inhouse")
                if (GrdSubAssemply.CurrentCell.ColumnIndex == 11)
                {
                    int RevNo = Convert.ToInt32(SW.SWGet_NameTwo("BomRevisionNo", "ViwJobcard", "SubAssJobCardNo", Convert.ToString(GrdSubAssemply.CurrentRow.Cells[0].Value), "SubItemCode", Convert.ToString(GrdSubAssemply.CurrentRow.Cells[1].Value)));
                    string BomItem = SW.SWGet_NameTwo("PartCode", "Tbl_BomRev", "PartCode", Convert.ToString(GrdSubAssemply.CurrentRow.Cells[2].Value), "RevNo", RevNo.ToString());
                    //if (string.IsNullOrEmpty(BomItem))
                    // {

                    Callsearch("EqualItem");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobInitiation");
                    FrmV.Show(this);
                    /// }
                }
                else
                {
                    e.Handled = true;
                }

            }
        }

        private void GrdSubAssemply_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSubAssemply);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void GrdSubAssemply_Enter(object sender, EventArgs e)
        {
            LblPress.Visible = true;
        }

        private void GrdSubAssemply_Leave(object sender, EventArgs e)
        {
            ChkQtyValidationNew();
            LblPress.Visible = false;
        }

        private void GrdSubAssemply_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void GrdSubAssemply_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            //ChkQtyValidation();
        }


        private bool ChkQtyValidationNew()
        {
            bool ChkQtyValidation = true;
            for (int i = 0; i < GrdSubAssemply.Rows.Count - 1; i++)
            {
                double JCQty = 0, BomQty = 0, EqualQty = 0;
                string Itemcode = Convert.ToString(GrdSubAssemply.Rows[i].Cells[2].Value);
                JCQty = Convert.ToDouble(GrdSubAssemply.Rows[i].Cells[8].Value);
                BomQty = Convert.ToDouble(GrdSubAssemply.Rows[i].Cells[5].Value);
                EqualQty = Convert.ToDouble(GrdSubAssemply.Rows[i].Cells[14].Value);

                if (string.IsNullOrEmpty(Itemcode.ToString()) || BomQty == 0)
                {
                    MessageBox.Show("Check ItemCode and BOM Qty");
                    ChkQtyValidation = false;
                    break;
                }

                if (!string.IsNullOrEmpty(Convert.ToString(GrdSubAssemply.Rows[i].Cells[11].Value)))
                {
                    if (EqualQty == 0)
                    {
                        MessageBox.Show("This Item --> " + Convert.ToString(GrdSubAssemply.Rows[i].Cells[4].Value) + "" + "  --> " + "EqualentItem Qty Should Be Must", SW.strCompanyName);
                        ChkQtyValidation = false;
                        break;
                    }
                }

                if (Math.Round(JCQty, 4) == 0 && Math.Round(EqualQty, 4) == 0)
                {

                    MessageBox.Show("This Item --> " + Convert.ToString(GrdSubAssemply.Rows[i].Cells[4].Value) + "" + "--> " + "Should Be Must Any One Item", SW.strCompanyName);
                    ChkQtyValidation = false;
                    break;
                }

                //if (Math.Round(JCQty, 4) >0  &&  Math.Round(EqualQty, 4) >0 )
                //{

                //    MessageBox.Show("This Item --> " + Convert.ToString(GrdSubAssemply.Rows[i].Cells[3].Value) + "" + "--> " + "Both Item Not Allowed,Select Any One Item", SW.strCompanyName);
                //    GrdSubAssemply.Rows[i].Cells[13].Value = "0.00";

                //    ChkQtyValidation = false;
                //    break;
                //}

                if (EqualQty > 0 && string.IsNullOrEmpty(Convert.ToString(GrdSubAssemply.Rows[i].Cells[11].Value)))
                {
                    MessageBox.Show("This Item --> " + Convert.ToString(GrdSubAssemply.Rows[i].Cells[4].Value) + "" + "--> " + "Equalent Item Should Be must ! ", SW.strCompanyName);
                    ChkQtyValidation = false;
                    break;
                }


            }
            return ChkQtyValidation;

        }
     
    }
}
            
      