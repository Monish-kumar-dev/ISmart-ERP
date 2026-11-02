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
using System.Reflection;
using System.Net;
using System.Net.Mail;
using System.Globalization;
using System.IO;
using System.Diagnostics;
namespace SWOT_MFG
{
    public partial class FrmPreDeliveryInsp : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();    
        String StrAction, ErrorResult;
        int _intIncNo;
        DataRow DRow3 = null;
        DataRow DRow2 = null;
        DataRow DRow1 = null;
        Double ActualQuanNew;
        
        DataRow DRowSl;


        DataTable DtData1, DtData2, DtData3, DtData5, DtData6;
        DataTable DtAllocate = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        DataTable DtAllocate2 = new DataTable();
        DataTable DtAllocate3 = new DataTable();
        DataTable DtAllocate4 = new DataTable();
        DataTable DtAllocate5 = new DataTable();
        DataTable DtAllocate6 = new DataTable();
        String UplodeFile = "";
        string FileExtension = "";
        string DrawingPath = "";
        SaveFileDialog sfd = new SaveFileDialog();
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;


      //  private double StartSlNo;
        private double EndSlNo;


        public FrmPreDeliveryInsp()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            TxtProName.ForeColor = Color.Gray;
            TxtProName.Text = "Press F1 For Help";
            this.TxtProName.Leave += new System.EventHandler(this.TxtProName_Leave);
            this.TxtProName.Enter += new System.EventHandler(this.TxtProName_Enter);

            TxtInsp1.ForeColor = Color.Gray;
            TxtInsp1.Text = "Press F1 For Help";
            this.TxtInsp1.Leave += new System.EventHandler(this.TxtInsp1_Leave);
            this.TxtInsp1.Enter += new System.EventHandler(this.TxtInsp1_Enter);

            TxtLocName.ForeColor = Color.Gray;
            TxtLocName.Text = "Press F1 For Help";
            this.TxtLocName.Leave += new System.EventHandler(this.TxtLocName_Leave);
            this.TxtLocName.Enter += new System.EventHandler(this.TxtLocName_Enter);
        }
        private void ReportAssign(string ReportVar, string TbName, string RptName, string KeyFld, string KeyFldDescription, string RptName1, string KeyName, string KeyNameDescription, int KeyType, string DateFld,
       int OptDt, int OptBas, int DiffRpt, string BaseFld, string BaseDescription, string BaseName, string BaseNamedescription, int BaseType, string Rpttitle, int OptBet)
        {
            MdlAuto.StrReportVar = ReportVar;
            MdlAuto.StrTbName = TbName;
            MdlAuto.StrRptName = RptName;
            MdlAuto.StrRptName1 = RptName1;
            MdlAuto.StrKeyFld = KeyFld;
            MdlAuto.StrKeyFldDescription = KeyFldDescription;
            MdlAuto.StrKeyName = KeyName;
            MdlAuto.StrKeyNameDescription = KeyNameDescription;
            MdlAuto.intKeyType = KeyType;
            MdlAuto.StrDateFld = DateFld;
            MdlAuto.intOptDt = OptDt;
            MdlAuto.intOptBas = OptBas;
            MdlAuto.intDiffRpt = DiffRpt;
            MdlAuto.strBaseFld = BaseFld;
            MdlAuto.strBaseDescription = BaseDescription;
            MdlAuto.strBaseName = BaseName;
            MdlAuto.strBaseNamedescription = BaseNamedescription;
            MdlAuto.intBaseType = BaseType;
            MdlAuto.Strtitle = Rpttitle;
            MdlAuto.intOptBet = OptBet;
        }
       
        private void CodeGen()
        {
            try
            {
                if (BtnSubmit.Text == "&Submit" && TxtLocationCode.Text != "")
                {
                    TxtAccYear.Text = MdlAuto.StrAccYearNew;
                    _intIncNo = SW.SWGetMaxCode1("Tbl_PreDeliveryInspHd", "IncNo", "LocationCode", TxtLocationCode.Text, "Accyear", TxtAccYear.Text);
                    TxtInsNo.Text = "PD"+Convert.ToString(string.Format("{0:D5}", _intIncNo));
                    TxtInsdt.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtInsdt.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtInsdt.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    }
                    
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void Emt()
        {
            if (TxtInsp1.Text == "Press F1 For Help")
            {
                TxtInsp1.Text = "";
            }
            if (TxtProName.Text == "Press F1 For Help")
            {
                TxtProName.Text = "";
            }
            if (TxtLocName.Text == "Press F1 For Help")
            {
                TxtLocName.Text = "";
            }
        }

        private void ShowDetails()
        {
            if (TxtProName.Text == "")
            {
                TxtProName.ForeColor = Color.Gray;
                TxtProName.Text = "Press F1 For Help";
                this.TxtProName.Leave += new System.EventHandler(this.TxtProName_Leave);
                this.TxtProName.Enter += new System.EventHandler(this.TxtProName_Enter);
            }
            if (TxtInsp1.Text == "")
            {
                TxtInsp1.ForeColor = Color.Gray;
                TxtInsp1.Text = "Press F1 For Help";
                this.TxtInsp1.Leave += new System.EventHandler(this.TxtInsp1_Leave);
                this.TxtInsp1.Enter += new System.EventHandler(this.TxtInsp1_Enter);
            }

            if (TxtLocName.Text == "")
            {
                TxtLocName.ForeColor = Color.Gray;
                TxtLocName.Text = "Press F1 For Help";
                this.TxtLocName.Leave += new System.EventHandler(this.TxtLocName_Leave);
                this.TxtLocName.Enter += new System.EventHandler(this.TxtLocName_Enter);
            }
        }


        private void CodeGenNew()
        {
            try
            {
                if (BtnSubmit.Text == "&Submit" && TxtLocationCode.Text != "")
                {
                    _intIncNo = SW.SWGetMaxCode1("Tbl_PreDeliveryInspHd", "IncNo", "LocationCode", TxtLocationCode.Text, "Accyear", TxtAccYear.Text);
                    TxtInsNo.Text ="PD"+ Convert.ToString(string.Format("{0:D5}", _intIncNo));
                }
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
                else if (StrAction == "Delete")
                {
                    FlagType = "Delete";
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
                CodeGenNew();
            }
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            string com = TxtLocationCode.Text + TxtInsNo.Text + "/" + TxtAccYear.Text;
            DataRow DRow = null;
             
            DtData.Columns.Add(new DataColumn("InspNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("Character", typeof(string)));
            DtData.Columns.Add(new DataColumn("Specification", typeof(string)));
            DtData.Columns.Add(new DataColumn("Tolerancemin", typeof(string)));
            DtData.Columns.Add(new DataColumn("Tolerancemax", typeof(string)));
            DtData.Columns.Add(new DataColumn("Classification", typeof(String)));
            DtData.Columns.Add(new DataColumn("Method", typeof(String)));
            DtData.Columns.Add(new DataColumn("P1", typeof(String)));
            DtData.Columns.Add(new DataColumn("P2", typeof(String)));
            DtData.Columns.Add(new DataColumn("P3", typeof(String)));
            DtData.Columns.Add(new DataColumn("P4", typeof(String)));
            DtData.Columns.Add(new DataColumn("P5", typeof(String)));
            DtData.Columns.Add(new DataColumn("P6", typeof(String)));
            DtData.Columns.Add(new DataColumn("P7", typeof(String)));
            DtData.Columns.Add(new DataColumn("P8", typeof(String)));
            DtData.Columns.Add(new DataColumn("P9", typeof(String)));
            DtData.Columns.Add(new DataColumn("P10", typeof(String)));
            DtData.Columns.Add(new DataColumn("Tolmin", typeof(string)));
            DtData.Columns.Add(new DataColumn("Tolmax", typeof(string)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(String)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));

            for (int i = 0; i < GrdPreDeliveryIns.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["InspNo"] = Convert.ToString(com);
                DRow["Character"] = Convert.ToString(GrdPreDeliveryIns.Rows[i].Cells[0].Value);
                DRow["Specification"] = Convert.ToString(GrdPreDeliveryIns.Rows[i].Cells[1].Value);
                DRow["Tolerancemin"] = Convert.ToString(GrdPreDeliveryIns.Rows[i].Cells[2].Value);
                DRow["Tolerancemax"] = Convert.ToString(GrdPreDeliveryIns.Rows[i].Cells[3].Value);
                DRow["Classification"] = Convert.ToString(GrdPreDeliveryIns.Rows[i].Cells[4].Value);
                DRow["Method"] = Convert.ToString(GrdPreDeliveryIns.Rows[i].Cells[5].Value);
                DRow["P1"] = Convert.ToString(GrdPreDeliveryIns.Rows[i].Cells[6].Value);
                DRow["P2"] = Convert.ToString(GrdPreDeliveryIns.Rows[i].Cells[7].Value);
                DRow["P3"] = Convert.ToString(GrdPreDeliveryIns.Rows[i].Cells[8].Value);
                DRow["P4"] = Convert.ToString(GrdPreDeliveryIns.Rows[i].Cells[9].Value);
                DRow["P5"] = Convert.ToString(GrdPreDeliveryIns.Rows[i].Cells[10].Value);
                DRow["P6"] = Convert.ToString(GrdPreDeliveryIns.Rows[i].Cells[11].Value);
                DRow["P7"] = Convert.ToString(GrdPreDeliveryIns.Rows[i].Cells[12].Value);
                DRow["P8"] = Convert.ToString(GrdPreDeliveryIns.Rows[i].Cells[13].Value);
                DRow["P9"] = Convert.ToString(GrdPreDeliveryIns.Rows[i].Cells[14].Value);
                DRow["P10"] = Convert.ToString(GrdPreDeliveryIns.Rows[i].Cells[15].Value);
                DRow["Tolmin"] = Convert.ToString(GrdPreDeliveryIns.Rows[i].Cells[16].Value);
                DRow["Tolmax"] = Convert.ToString(GrdPreDeliveryIns.Rows[i].Cells[17].Value);
                DRow["Remarks"] = Convert.ToString(GrdPreDeliveryIns.Rows[i].Cells[18].Value);
                DRow["SINo"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }
            DataTable Dt2 = new DataTable();
            DataTable DtAllocatepara = new DataTable();
            DataRow DRow2 = null;
            DtAllocatepara.Rows.Clear();

            Dt2.Columns.Add("Character", typeof(String));
            Dt2.Columns.Add("Range", typeof(String));
            Dt2.Columns.Add("Parameter", typeof(String));
            Dt2.Columns.Add("Value", typeof(String));
            Dt2.Columns.Add(new DataColumn("SLNO", typeof(int)));

            if (flexparameters.Rows.Count > 1)
            {
                for (int i = 1; i < flexparameters.Rows.Count; i++)
                {
                    for (int j = 1; j < flexparameters.Cols.Count; j++)
                    {
                        if (Convert.ToString(flexparameters[0, j]) != "Parameters")
                        {

                            DRow = Dt2.NewRow();
                            DRow["Character"] = Convert.ToString(flexparameters[0, j]);
                            DRow["Range"] = Convert.ToString(flexparameters[1, j]);
                            DRow["Parameter"] = Convert.ToString(flexparameters[i, 1]);
                            DRow["Value"] = Convert.ToString(flexparameters[i, j]);
                            DRow["SLNO"] = Convert.ToInt32(i + 1);
                            Dt2.Rows.Add(DRow);
                            DtAllocatepara = Dt2;
                        }

                    }
                }
            }

            DtAllocate3 = DtData3;
            DtAllocate2 = DtData2;
            DtAllocate1 = DtData1;
            DtAllocate5 = DtData5;
            DtAllocate6 = DtData6;
            String Semi = "0";
            if (ChkSemiFinished.Checked == true)
            {
                Semi = "1";
            }
            else
            {
                Semi = "0";
            }

            DtInsert = BL.PreDeliveryInsp(TxtLocationCode.Text, com.ToString(), TxtAccYear.Text, TxtInsdt.Text, _intIncNo.ToString(), TxtPartcode.Text,
            TxtPartname.Text,txtLotQty.Text,txtTotQty.Text,TxtAccqty.Text,TxtCondAcptQty.Text,TxtRejQty.Text,TxtReworkqty.Text,
            TxtInsBy.Text, TxtAppBy.Text,TxtRemark.Text, SWOT_MFG.MdlAuto.StrUserName, SW.SWDateNow(),
            FlagType, DtAllocate, DtAllocate1, DtAllocate2, DtAllocate3, DtAllocate5,DtAllocate6, TxtCert1.Text, TxtCert2.Text, TxtCert3.Text, TxtCert4.Text, TxtCert5.Text, Semi,
            CmbType.Text, TxtSampQty.Text, TxtMGrnno.Text, TxtMItemCode.Text, CboDisAssemble.Text, DtAllocatepara, txtFinalInspNo.Text);           
            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error"||ErrorResult=="No Records")
            {
                MessageBox.Show("Inspection No" + " " + _intIncNo + " " + "" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                // DataSet DS = new DataSet();
                //DS = BL.Qualitysettingscreen("SelectDynamicPara", "");
                //int row = DS.Tables[0].Rows.Count;
                //if (row > 0)
                //{
                //    if (Convert.ToString(DS.Tables[0].Rows[0]["DynamicPara"]) == "1")
                //    {

                //        BtnRpt.Enabled = true;
                //        BtnRpt.Visible = true;
                //        if (MessageBox.Show("Do you want Print the Report Click the Test Report Button", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                //        {
                //            //return;
                //        }
                //    }
                //    else
                //    {

                //        BtnRpt.Enabled = false;
                //        BtnRpt.Visible = false;
                //    }
                //}
                //else
                //{

                //    BtnRpt.Enabled = false;
                //    BtnRpt.Visible = false;
                //}
                SW.SetFunctionalrights("Quality", "Pre Dispatch Inspection");
                SW.SWFormButtonStatus(this, StrAction);
                StrAction = "Save";
                BtnSubmit.Text = "&Submit";               
                DtData.Rows.Clear();
                DtData1.Rows.Clear();
                DtData2.Rows.Clear();
                DtData3.Rows.Clear();
                DtData5.Rows.Clear();
                PnlInspParameters.Visible = false;
                groupBox3.Visible = true;
                DtData6.Rows.Clear();
                DtAllocate5.Rows.Clear();
                GrdPreDeliveryIns.Rows.Clear();             
                GrdRej.Rows.Clear();
                GrdRework.Rows.Clear();
                GrdJobcard.Rows.Clear();
                SW.SWCntrlsClear(this);

                if (TxtLocationCode.Text == "")
                {
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                }

                FillGrid();
                CodeGen();
          ///      Dtp1.Value = DateTime.Now;
                TxtLocationCode.Focus();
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
                    case "Insp":
                        if (TxtLocName.Text == "Press F1 For Help" && TxtProName.Text == "Press F1 For Help")
                        {
                            SW.SWComSearch("Select DISTINCT A.InspNo,A.InspDt,A.PartNo,A.PartName from Tbl_PreDeliveryInspHd A where A.Accyear='" + MdlAuto.StrAccYear + "' and A.InspDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "Insp", "A.InspNo", "A.InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "A.PartNo", "Part No", "A.PartName", "Part Name", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocName.Text != "Press F1 For Help" && TxtProName.Text == "Press F1 For Help")
                        {
                            SW.SWComSearch("Select DISTINCT A.InspNo,A.InspDt,A.PartNo,A.PartName from Tbl_PreDeliveryInspHd A where A.Accyear='" + MdlAuto.StrAccYear + "' and A.LocationCode='" + TxtLocCode.Text + "'and A.InspDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "Insp", "A.InspNo", "A.InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "A.PartNo", "Part No", "A.PartName", "Part Name", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocName.Text == "Press F1 For Help" && TxtProName.Text != "Press F1 For Help")
                        {
                            SW.SWComSearch("Select DISTINCT A.InspNo,A.InspDt,A.PartNo,A.PartName from Tbl_PreDeliveryInspHd A where A.Accyear='" + MdlAuto.StrAccYear + "' and A.PartNo='" + TxtProCode.Text + "'and A.InspDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "Insp", "A.InspNo", "A.InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "A.PartNo", "Part No", "A.PartName", "Part Name", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocName.Text != "Press F1 For Help" && TxtProName.Text != "Press F1 For Help")
                        {
                            SW.SWComSearch("Select DISTINCT A.InspNo,A.InspDt,A.PartNo,A.PartName from Tbl_PreDeliveryInspHd A where A.Accyear='" + MdlAuto.StrAccYear + "' and A.LocationCode='" + TxtLocCode.Text + "' and A.PartNo='" + TxtProCode.Text + "'and A.InspDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "Insp", "A.InspNo", "A.InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "A.PartNo", "Part No", "A.PartName", "Part Name", "", "", "", "", "", "", "", 0, "");
                        }
                        break;
                    case "FinalInspNo":
                        string sqlFInal;
                        //sql = "select * from(select  a.ItemCode,c.CustomerPartNo,c.ItemName,sum(a.Quantity) as Quantity,a.LocationCode  from viwpartstockflow as a ,tbl_itemhd  as c where a.itemcode=c.ItemCode     and a.LocationCode='" + TxtLocationCode.Text + "' group by a.ItemCode,c.CustomerPartNo,c.ItemName,a.LocationCode union all   select  a.ItemCode,c.CustomerPartNo,c.ItemName,sum(a.Quantity) as Quantity,b.LocationCode from viwpartstockflowTool as a, Tbl_PartStock b, tbl_itemhd  as c where a.itemcode=b.itemcode and a.itemcode=c.ItemCode and c.ItemCode=b.ItemCode      and a.jobcardno=b.jobcardno  and b.LocationCode='" + TxtLocationCode.Text + "' group by a.ItemCode,c.CustomerPartNo,c.ItemName,b.LocationCode) as  a";               
                        //SW.SWComSearch(sql, "Part", "a.ItemCode", "a.CustomerPartNo", this, "", "Product Code", "Customer Part No", "Desc", "a.ItemName", "ItemName", "a.Quantity", "Quantity", "", "", "", "", "", "", "", 0, "");
                        sqlFInal = "select InspNo, PartNo,PartName,TotalQty,AcceptedQty from ViwfinalDespatchPnd where LocationCode='" + TxtLocationCode.Text + "' and  AccYear in ('" + MdlAuto.StrAccYear + "',Convert(varchar(50),left('" + MdlAuto.StrAccYear + "',4)-1) +'-' + Convert(varchar(50),year(getdate())))  ";
                        SW.SWComSearch(sqlFInal, "FinalInspNo", "InspNo", "PartNo", this, "", "Insp No", "Part No", "Desc", "PartName", "Item Name", "TotalQty", "Insp Quantity", "AcceptedQty", "Accepted Qty", "", "", "", "", "", 0, "");
                        break;

                    case "Part":
                        string sql;
                        //sql = "select * from(select  a.ItemCode,c.CustomerPartNo,c.ItemName,sum(a.Quantity) as Quantity,a.LocationCode  from viwpartstockflow as a ,tbl_itemhd  as c where a.itemcode=c.ItemCode     and a.LocationCode='" + TxtLocationCode.Text + "' group by a.ItemCode,c.CustomerPartNo,c.ItemName,a.LocationCode union all   select  a.ItemCode,c.CustomerPartNo,c.ItemName,sum(a.Quantity) as Quantity,b.LocationCode from viwpartstockflowTool as a, Tbl_PartStock b, tbl_itemhd  as c where a.itemcode=b.itemcode and a.itemcode=c.ItemCode and c.ItemCode=b.ItemCode      and a.jobcardno=b.jobcardno  and b.LocationCode='" + TxtLocationCode.Text + "' group by a.ItemCode,c.CustomerPartNo,c.ItemName,b.LocationCode) as  a";               
                        //SW.SWComSearch(sql, "Part", "a.ItemCode", "a.CustomerPartNo", this, "", "Product Code", "Customer Part No", "Desc", "a.ItemName", "ItemName", "a.Quantity", "Quantity", "", "", "", "", "", "", "", 0, "");
                        sql = "select a.PartNo,b.CustomerPartNo,a.PartName,a.TotalQty,a.AcceptedQty from ViwfinalDespatchPnd a ,tbl_itemhd b where a.PartNo=b.ItemCode and LocationCode='" + TxtLocationCode.Text + "' and  a.AccYear in ('" + MdlAuto.StrAccYear + "',Convert(varchar(50),left('" + MdlAuto.StrAccYear + "',4)-1) +'-' + Convert(varchar(50),year(getdate())))  ";
                        SW.SWComSearch(sql, "Part", "a.PartNo", "b.CustomerPartNo", this, "where", "Product Code", "Customer Part No", "Desc", "a.PartName", "ItemName", "a.TotalQty", "Quantity", "a.AcceptedQty", "AcceptedQty", "", "", "", "", "", 0, "");                   
                        break;

                    case "SemiPart":
                        string sql1;
                       // (sharmi)//sql1 = "Select * From (Select A.ItemCode,B.RetItemName,B.CustomerPartNo,Sum(A.Quantity) As Qty From Tbl_PartStock A,Tbl_FlowProcessDt B,Tbl_ItemHd C Where A.ItemCode=B.RetItemCode and B.ItemCode=C.ItemCode  and a.LocationCode='" + TxtLocationCode.Text + "' group by A.ItemCode,B.RetItemName,B.CustomerPartNo Having Sum(A.Quantity)>0) As A where 1=1 ";
                        sql1 = "Select * From (Select A.ItemCode,B.RetItemName,B.CustomerPartNo,Sum(A.Quantity) As Qty From Tbl_PartStock A,Tbl_FlowProcessDt B,Tbl_ItemHd C Where A.ItemCode=B.RetItemCode and B.ItemCode=C.ItemCode  and a.LocationCode='" + TxtLocationCode.Text + "' group by A.ItemCode,B.RetItemName,B.CustomerPartNo Having Sum(A.Quantity)>0 union all select a.ItemCode,b.CustomerPartNo,b.ItemName,sum(a.Quantity) as Quantity  from Tbl_PartStock a,Tbl_ItemHd b where a.ItemCode=b.ItemCode and a.Quantity>0 and a.LocationCode='" + TxtLocationCode.Text + "'and b.NPD='1' and  b.MainGroup='SF' group by a.ItemCode,b.ItemName,b.CustomerPartNo) As A where 1=1 ";
                        SW.SWComSearch(sql1, "SemiPart", "A.ItemCode", "A.RetItemName", this, "", "Item Code", "Item Name", "Desc", "CustomerPartNo", "Customer PartNo", "Qty", "Quantity", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "AssPartNo":
                        SW.SWComSearch(" select MaterialCode,MaterialName  from tbl_bomdt where   CategoryCode not in ('RM','BO','CM') and PartCode='" + TxtRwPartNo.Text + "'", "AssPartNo", "MaterialCode", "MaterialName", this, "where", "Material Code", "Material Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "JobCard":
                        SW.SWComSearch("Select distinct a.JobCardNo,a.ItemCode,c.ItemName,a.Quantity From Tbl_PartStock a,Tbl_ItemHd c where a.ItemCode=c.ItemCode and a.ItemCode='" + TxtPartcode.Text + "' and Quantity>0", "JobCard", "a.JobCardNo", "a.ItemCode", this, "where", "JobCard No", "Part No", "Desc", "c.ItemName", "Part Name", "a.Quantity", "Quantity", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "SemiJobCard":
                        SW.SWComSearch("Select distinct a.JobCardNo,a.ItemCode,c.RetItemName,a.Quantity From Tbl_PartStock a,Tbl_FlowProcessDt c where a.ItemCode=c.RetItemCode and a.ItemCode='" + TxtPartcode.Text + "' and Quantity>0", "SemiJobCard", "a.JobCardNo", "a.ItemCode", this, "where", "JobCard No", "Part No", "Desc", "c.RetItemName", "Part Name", "a.Quantity", "Quantity", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Reject":
                        SW.SWComSearch("select distinct ReasonCode,ReasonName from Tbl_Reason where ReasonType='Quality'", "Reject", "ReasonCode", "ReasonName", this, "where", "Reason Code", "Reason Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Rework":
                        SW.SWComSearch("select distinct ReasonCode,ReasonName  from Tbl_Reason where ReasonType='Quality'", "Rework", "ReasonCode", "ReasonName", this, "where", "Reason Code", "Reason Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Opcode":
                        if (txtAssPartNo.Text == "")
                        {
                            SW.SWComSearch("select  b.operationcode,b.OperationName   from tbl_flowprocessdt as a , tbl_operation as b where a.opcode=b.OperationCode and a.ItemCode='" + TxtPartcode.Text + "'", "Opcode", "b.operationcode", "b.OperationName", this, "where", "Operation Code", "Operation Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("select  b.operationcode,b.OperationName   from tbl_flowprocessdt as a , tbl_operation as b where a.opcode=b.OperationCode and a.ItemCode='" + txtAssPartNo.Text + "'", "Opcode", "b.operationcode", "b.OperationName", this, "where", "Operation Code", "Operation Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;
                    case "InsBy":
                        SW.SWComSearch("select distinct EmployeeCode,EmployeeName  from Tbl_EmployeeMaster", "InsBy", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "AppBy":
                        SW.SWComSearch("select distinct EmployeeCode,EmployeeName  from Tbl_EmployeeMaster", "AppBy", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Location":
                        //SW.SWComSearch("select distinct LocationCode,LocationName from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        String StrSql = "SELECT distinct A.LocationCode , B.LocationName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '" + MdlAuto.StrUserName + "'";
                        SW.SWComSearch(StrSql, "Location", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Item":
                        if (TxtLocName.Text == "Press F1 For Help" && TxtInsp1.Text == "Press F1 For Help")
                        {
                            SW.SWComSearch(" Select DISTINCT a.PartNo,a.PartName,b.CustomerPartNo from Tbl_PreDeliveryInspHd a,Tbl_ItemHd b where a.PartNo=b.ItemCode and a.Accyear='" + MdlAuto.StrAccYear + "' and a.InspDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "Item", "a.PartNo", "a.PartName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocName.Text != "Press F1 For Help" && TxtInsp1.Text == "Press F1 For Help")
                        {
                            SW.SWComSearch(" Select DISTINCT a.PartNo,a.PartName,b.CustomerPartNo from Tbl_PreDeliveryInspHd a,Tbl_ItemHd b where a.PartNo=b.ItemCode and a.Accyear='" + MdlAuto.StrAccYear + "' and a.InspDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "Item", "a.PartNo", "a.PartName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocName.Text == "Press F1 For Help" && TxtInsp1.Text != "Press F1 For Help")
                        {
                            SW.SWComSearch(" Select DISTINCT a.PartNo,a.PartName,b.CustomerPartNo from Tbl_PreDeliveryInspHd a,Tbl_ItemHd b where a.PartNo=b.ItemCode and a.Accyear='" + MdlAuto.StrAccYear + "' and a.InspDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "Item", "a.PartNo", "a.PartName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocName.Text != "Press F1 For Help" && TxtInsp1.Text != "Press F1 For Help")
                        {
                            SW.SWComSearch(" Select DISTINCT a.PartNo,a.PartName,b.CustomerPartNo from Tbl_PreDeliveryInspHd a,Tbl_ItemHd b where a.PartNo=b.ItemCode and a.Accyear='" + MdlAuto.StrAccYear + "' and a.InspDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "Item", "a.PartNo", "a.PartName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;

                    case "selectLocation":
                        if (TxtInsp1.Text == "Press F1 For Help" && TxtProName.Text == "Press F1 For Help")
                        {
                            SW.SWComSearch("select Distinct a.LocationCode,b.LocationName from Tbl_PreDeliveryInspHd a,Tbl_Location b where a.LocationCode=b.LocationCode and Accyear='" + MdlAuto.StrAccYear + "' and InspDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "selectLocation", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtInsp1.Text != "Press F1 For Help" && TxtProName.Text == "Press F1 For Help")
                        {
                            SW.SWComSearch("select Distinct a.LocationCode,b.LocationName from Tbl_PreDeliveryInspHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.InspNo='" + TxtInsp1.Text + "'and  a.Accyear='" + MdlAuto.StrAccYear + "' and a.InspDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "selectLocation", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtInsp1.Text == "Press F1 For Help" && TxtProName.Text != "Press F1 For Help")
                        {
                            SW.SWComSearch("select Distinct a.LocationCode,b.LocationName from Tbl_PreDeliveryInspHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.PartNo='" + TxtProCode.Text + "'and  a.Accyear='" + MdlAuto.StrAccYear + "' and a.InspDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "selectLocation", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtInsp1.Text != "Press F1 For Help" && TxtProName.Text != "Press F1 For Help")
                        {
                            SW.SWComSearch("select Distinct a.LocationCode,b.LocationName from Tbl_PreDeliveryInspHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.InspNo='" + TxtInsp1.Text + "'and a.PartNo='" + TxtProCode.Text + "'and  a.Accyear='" + MdlAuto.StrAccYear + "' and a.InspDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "selectLocation", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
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
                    case "Insp":
                        TxtInsp1.Text = Convert.ToString(FrmView.listvar);
                        break;
                    case "FinalInspNo":
                        txtFinalInspNo.Text = FrmView.listvar;
                        TxtPartcode.Text = FrmView.ListSubVar;
                        TxtPartname.Text = FrmView.ListSubVar1;
                        txtTotQty.Text = FrmView.ListSubVar2;
                        txtLotQty.Text = FrmView.ListSubVar2;
                        TxtAccqty.Text = FrmView.ListSubVar3;
                          //DisplayPartSpecNew(FrmView.listvar);
                          DisplayHeaderTablenew(FrmView.listvar, "SelectHd");
                          DisplayDtTablenew(FrmView.listvar, "SelectDt");
                          DisplayJobcardTablenew("SelectJobNew", FrmView.listvar);
                          DisplayRejectTablenew("SelectRejnew", FrmView.listvar);
                          DisplayRwTablenew("SelectRewnew", FrmView.listvar);
                          DisplaySlNonew("SlNo", FrmView.listvar);
                          DisplayMGrnnonew("SelectMGrnno", FrmView.listvar);
                        //DisplayFinalDynamicPara("SelectPARA", sp);
                        //DisplayParameterNew(FrmView.listvar);
                        break;
                    
                    case "Part":
                        TxtPartcode.Text = FrmView.listvar;
                        TxtCustPart.Text = FrmView.ListSubVar;
                        TxtPartname.Text = FrmView.ListSubVar1;
                        //TxtAccqty.Text = "0";
                        TxtReworkqty.Text = "0";
                        TxtRejQty.Text = "0";
                        txtLotQty.Text = FrmView.ListSubVar2;
                        txtTotQty.Text = FrmView.ListSubVar2;
                        TxtAccqty.Text = FrmView.ListSubVar2;
                        txtLotQty.Focus();
                        DisplayPartSpec(FrmView.listvar);
                        DisplayParameter(FrmView.listvar);
                        DtData3.Rows.Clear();
                        DtData5.Rows.Clear();
                        GrdJobcard.Rows.Clear();
                        GrdSerialNo.Rows.Clear();
                        txtsJobCardNo.Text = "";
                        txtSProductCode.Text="";
                        //DisplayDynamicPara(FrmView.listvar);
                        
                        break;

                    case "SemiPart":
                        TxtPartcode.Text = FrmView.listvar;
                        TxtCustPart.Text = FrmView.ListSubVar1;
                        TxtPartname.Text = FrmView.ListSubVar;
                        TxtAccqty.Text = "0";
                        TxtReworkqty.Text = "0";
                        TxtRejQty.Text = "0";
                        txtLotQty.Text = FrmView.ListSubVar2;
                        txtTotQty.Text = FrmView.ListSubVar2;
                        txtLotQty.Focus();
                        string Item = SW.SWGet_Name("ItemCode", "Tbl_FlowProcessDt", "RetItemCode", FrmView.listvar);
                        DisplayPartSpec(Item);
                        DtData3.Rows.Clear();
                        DtData5.Rows.Clear();
                        GrdJobcard.Rows.Clear();
                        GrdSerialNo.Rows.Clear();
                        txtsJobCardNo.Text = "";
                        txtSProductCode.Text = "";

                        break;

                    case "InsBy":
                        TxtInsBy.Text = FrmView.ListSubVar;
                        TxtAppBy.Focus();
                        break;

                    case "AppBy":
                        TxtAppBy.Text = FrmView.ListSubVar;
                        TxtRemark.Focus();
                        break;

                    case "Reject":
                        int RowCount;
                        if (SW.SWGridCheckReapted(GrdRej, FrmView.listvar, 0))
                        {
                            GrdRej.Rows.Add();
                            RowCount = GrdRej.RowCount;
                            GrdRej.Rows[RowCount - 2].Cells[0].Value = FrmView.listvar;
                            GrdRej.Rows[RowCount - 2].Cells[1].Value = FrmView.ListSubVar;
                            GrdRej.Rows[RowCount - 2].Cells[2].Selected = true;
                            GrdRej.CurrentCell = GrdRej.Rows[RowCount - 2].Cells[2];
                        }
                        else
                        {
                            MessageBox.Show("This Reason Code Already Exist", SW.strCompanyName);
                        }
                        break;


                    case "Opcode":

                        string strReasonCode = "";
                        if (GrdRework.CurrentRow.Cells[2].Value == null)
                        {
                            strReasonCode = "";
                        }
                        else
                        {
                            strReasonCode = GrdRework.CurrentRow.Cells[2].Value.ToString();
                        }


                        if (SW.SWGridCheckReaptedTwo(GrdRework, FrmView.listvar, strReasonCode, 0, 2))
                        {
                            GrdRework.Rows.Add();
                            RowCount = GrdRework.RowCount;
                            GrdRework.Rows[RowCount - 2].Cells[0].Value = FrmView.listvar;
                            GrdRework.Rows[RowCount - 2].Cells[1].Value = FrmView.ListSubVar;
                            GrdRework.Rows[RowCount - 2].Cells[2].Selected = true;
                            GrdRework.CurrentCell = GrdRework.Rows[RowCount - 2].Cells[2];
                        }
                        else
                        {
                            MessageBox.Show("This Operation Code Already Exist", SW.strCompanyName);
                        }
                        break;
                    case "Rework":

                         string strOperationCode = "";
                           if (GrdRework.CurrentRow.Cells[0].Value == null)
                            {
                                strOperationCode = "";
                            }
                            else
                            {
                                strOperationCode = GrdRework.CurrentRow.Cells[0].Value.ToString();
                            }
                             if (SW.SWGridCheckReaptedTwo(GrdRework, strOperationCode, FrmView.listvar, 0, 2))
                            {
                          
                                RowCount = GrdRework.RowCount;
                                GrdRework.Rows[RowCount - 2].Cells[2].Value = FrmView.listvar;
                                GrdRework.Rows[RowCount - 2].Cells[3].Value = FrmView.ListSubVar;
                                GrdRework.Rows[RowCount - 2].Cells[4].Selected = true;
                                GrdRework.CurrentCell = GrdRework.Rows[RowCount - 2].Cells[4];
                            }
                            else
                            {
                                MessageBox.Show("This Reason Code Already Exist", SW.strCompanyName);
                            }
                        break;

                    case "JobCard":
                        if (SW.SWGridCheckReapted(GrdJobcard, FrmView.listvar, 0))
                        {
                            GrdJobcard.Rows.Add();
                            RowCount = GrdJobcard.RowCount;
                            GrdJobcard.Rows[RowCount - 2].Cells[0].Value = FrmView.listvar;
                            GrdJobcard.Rows[RowCount - 2].Cells[1].Value = FrmView.ListSubVar2;
                            GrdJobcard.Rows[RowCount - 2].Cells[1].Selected = true;
                            GrdJobcard.CurrentCell = GrdJobcard.Rows[RowCount - 2].Cells[1];
                        }
                        else
                        {
                            MessageBox.Show("This JobCard No Already Exist", SW.strCompanyName);
                        }
                        break;

                    case "SemiJobCard":
                        if (SW.SWGridCheckReapted(GrdJobcard, FrmView.listvar, 0))
                        {
                            GrdJobcard.Rows.Add();
                            RowCount = GrdJobcard.RowCount;
                            GrdJobcard.Rows[RowCount - 2].Cells[0].Value = FrmView.listvar;
                            GrdJobcard.Rows[RowCount - 2].Cells[1].Value = FrmView.ListSubVar2;
                            GrdJobcard.Rows[RowCount - 2].Cells[1].Selected = true;
                            GrdJobcard.CurrentCell = GrdJobcard.Rows[RowCount - 2].Cells[1];
                        }
                        else
                        {
                            MessageBox.Show("This JobCard No Already Exist", SW.strCompanyName);
                        }
                        break;
                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        GrdJobcard.Rows.Clear();
                        DtData3.Rows.Clear();
                        DtData5.Rows.Clear();
                        CodeGen();
                        //TxtPartcode.Focus();
                        break;

                    case "Item":
                        TxtProCode.Text = FrmView.listvar;
                        TxtProName.Text = FrmView.ListSubVar;
                        break;

                    case "selectLocation":
                        TxtLocCode.Text = FrmView.listvar;
                        TxtLocName.Text = FrmView.ListSubVar;
                        break;
                    case"AssPartNo":
                        txtAssPartNo.Text = FrmView.listvar;
                        GrdRework.Rows.Clear();
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayHeaderTablenew(String InspNo, String FlagType)
        {
            try
            {
                DataTable DT = new DataTable();
                DT = BL.FinalInspSelect("SelectHd", InspNo, SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text, "", 0, "", "", "", "", "", "");
                int row = DT.Rows.Count;
                if (row > 0)
                {
                    //TxtAccYear.Text = DT.Rows[0]["Accyear"].ToString();
                    //TxtInsdt.Text = (Convert.ToDateTime(DT.Rows[0]["InspDt"]).ToString("dd/MM/yyyy"));
                    //TxtPartcode.Text = DT.Rows[0]["PartNo"].ToString();
                    TxtCustPart.Text = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", DT.Rows[0]["PartNo"].ToString());
                    TxtPartname.Text = DT.Rows[0]["PartName"].ToString();
                    //txtTotQty.Text = DT.Rows[0]["TotalQty"].ToString();
                    //TxtAccqty.Text = DT.Rows[0]["AcceptedQty"].ToString();
                    //TxtCondAcptQty.Text = DT.Rows[0]["ConAcceptedQty"].ToString();
                    //TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                    TxtRejQty.Text = DT.Rows[0]["RejectedQty"].ToString();
                    if (TxtRejQty.Text == "")
                    {
                    }
                    else
                    {
                        BtnRej.Enabled = true;
                    }
                    TxtReworkqty.Text = DT.Rows[0]["ReworkQty"].ToString();
                    if (TxtReworkqty.Text == "")
                    {
                    }
                    else
                    {
                        BtnRework.Enabled = true;
                    }
                    txtLotQty.Text = DT.Rows[0]["LotSize"].ToString();
                    TxtInsBy.Text = DT.Rows[0]["InspBy"].ToString();
                    TxtAppBy.Text = DT.Rows[0]["ApproveBy"].ToString();
                    TxtRemark.Text = DT.Rows[0]["Remarks"].ToString();
                    //TxtLocationCode.Text = DT.Rows[0]["LocationCode"].ToString();
                    //TxtLocationName.Text = SW.SWGetTblFld("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text, "", "", "", "");
                    TxtSampQty.Text = DT.Rows[0]["SampleQty"].ToString();
                    CmbType.Text = DT.Rows[0]["InspType"].ToString();
                    if (DT.Rows[0]["CertNo1"].ToString() == "")
                    {
                        TxtCert1.Text = "";
                    }
                    else
                    {
                        TxtCert1.Text = DT.Rows[0]["CertNo1"].ToString();
                    }
                    if (DT.Rows[0]["CertNo2"].ToString() == "")
                    {
                        TxtCert2.Text = "";
                    }
                    else
                    {
                        TxtCert2.Text = DT.Rows[0]["CertNo2"].ToString();
                    }
                    if (DT.Rows[0]["CertNo3"].ToString() == "")
                    {
                        TxtCert3.Text = "";
                    }
                    else
                    {
                        TxtCert3.Text = DT.Rows[0]["CertNo3"].ToString();
                    }
                    if (DT.Rows[0]["CertNo4"].ToString() == "")
                    {
                        TxtCert4.Text = "";
                    }
                    else
                    {
                        TxtCert4.Text = DT.Rows[0]["CertNo4"].ToString();
                    }
                    if (DT.Rows[0]["CertNo5"].ToString() == "")
                    {
                        TxtCert5.Text = "";
                    }
                    else
                    {
                        TxtCert5.Text = DT.Rows[0]["CertNo5"].ToString();
                    }
                    if (DT.Rows[0]["SemiFinished"].ToString() == "1")
                    {
                        ChkSemiFinished.Checked = true;
                    }
                    else
                    {
                        ChkSemiFinished.Checked = false;
                    }
                    TxtMGrnno.Text = DT.Rows[0]["Mgrnno"].ToString();
                    TxtMItemCode.Text = DT.Rows[0]["Mitemcode"].ToString();
                    CboDisAssemble.Text = DT.Rows[0]["Disassemble"].ToString();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayDtTablenew(String InspNo, String FlagType)
        {
            try
            {
                DataTable DT = new DataTable();
                DT = BL.FinalInspSelect("SelectDt", InspNo, "", "", "", 0, "", "", "", "", "", "");
                int row = DT.Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        GrdPreDeliveryIns.Rows.Add();
                        GrdPreDeliveryIns.Rows[i].Cells[0].Value = DT.Rows[i]["Character"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[1].Value = DT.Rows[i]["Specification"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[2].Value = DT.Rows[i]["Tolerancemin"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[3].Value = DT.Rows[i]["Tolerancemax"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[4].Value = DT.Rows[i]["Classification"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[5].Value = DT.Rows[i]["Method"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[6].Value = DT.Rows[i]["P1"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[7].Value = DT.Rows[i]["P2"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[8].Value = DT.Rows[i]["P3"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[9].Value = DT.Rows[i]["P4"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[10].Value = DT.Rows[i]["P5"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[11].Value = DT.Rows[i]["P6"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[12].Value = DT.Rows[i]["P7"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[13].Value = DT.Rows[i]["P8"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[14].Value = DT.Rows[i]["P9"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[15].Value = DT.Rows[i]["P10"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[16].Value = DT.Rows[i]["Tolmin"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[17].Value = DT.Rows[i]["Tolmax"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[18].Value = DT.Rows[i]["Remarks"].ToString();
                        if (SW.ChkRepeatDataThree("Tbl_ItemSpecification", "Characterstics", DT.Rows[i]["Character"].ToString(),
                            "Specification", DT.Rows[i]["Specification"].ToString(), "ItemCode", TxtPartcode.Text) == false)
                        {
                            GrdPreDeliveryIns.Rows[i].Cells[0].ReadOnly = true;
                            GrdPreDeliveryIns.Rows[i].Cells[1].ReadOnly = true;
                            GrdPreDeliveryIns.Rows[i].Cells[2].ReadOnly = true;
                            GrdPreDeliveryIns.Rows[i].Cells[3].ReadOnly = true;
                            GrdPreDeliveryIns.Rows[i].Cells[4].ReadOnly = true;
                            GrdPreDeliveryIns.Rows[i].Cells[5].ReadOnly = true;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayJobcardTablenew(String FlagType, string InspNo)
        {
            try
            {
                DataTable dtjob = new DataTable();
                dtjob=BL.FinalInspSelect(FlagType, InspNo, "", "", "", 0, "", "", "", "", "", "");
                 int row = dtjob.Rows.Count;
                if (row > 0)
                {
                    DtData3 = dtjob.Copy();
                  
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayRejectTablenew(String FlagType, string InspNo)
        {
            try
            {
                DataTable Dtrej = new DataTable();
                Dtrej = BL.FinalInspSelect(FlagType, InspNo, "", "", "", 0, "", "", "", "", "", "");
                 int row = Dtrej.Rows.Count;
                 if (row > 0)
                 {
                     DtData1 = Dtrej.Copy();
                 }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayRwTablenew(String FlagType, String InspNo)
        {
            try
            {
                DataTable DtRw = new DataTable();
                DtRw = BL.FinalInspSelect(FlagType, InspNo, "", "", "", 0, "", "", "", "", "", "");
                 int row = DtRw.Rows.Count;
                 if (row > 0)
                 {
                     DtData2 = DtRw.Copy();
                 }
               
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayMGrnnonew(String FlagType, string InspNo)
        {
            try
            {
                DtData6 = BL.FinalInspSelect(FlagType, InspNo, "", "", "", 0, "", "", "", "", "", "");
                int row = DtData6.Rows.Count;

                if (row > 0)
                {
                    GrdMGrnno.Rows.Fixed = 1;
                    GrdMGrnno.DataSource = DtData6;
                    SW.SWRowHeaderNoComp(GrdMGrnno);

                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplaySlNonew(String FlagType, String InspNo)
        {
            try
            {
                 DataTable DtSIno = new DataTable();
                DtSIno = BL.FinalInspSelect(FlagType, InspNo, "", "", "", 0, "", "", "", "", "", "");
                 int row = DtSIno.Rows.Count;
                 if (row > 0)
                 {
                     DtData5 = DtSIno.Copy();
                 }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayDynamicPara(String ItemCode)
        {
            try
            {
                DataSet DS = new DataSet();
                DS = BL.Qualitysettingscreen("SelectDynamicPara", "");
                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    if (Convert.ToString(DS.Tables[0].Rows[0]["DynamicPara"]) == "1")
                    {

                        PnlInspParameters.Visible = true;
                        groupBox3.Visible = false;

                        DataTable InspParam = new DataTable();
                        TxtAccqty.Text = TxtAccqty.Text;
                        Double QQty = 0;

                        InspParam = BL.PreDeliveryInspSelect("FillITEMPARA", TxtPartcode.Text, "", "", "", 0, "", "", "", "", "", "");

                        flexparameters.Rows.Count = 2;
                        flexparameters.Rows.Fixed = 2;
                        flexparameters.Cols.Count = 0;
                        flexparameters.Cols.Count += 1;
                        flexparameters[0, flexparameters.Cols.Count - 1] = "Sl No";
                        flexparameters.Cols.Count += 1;
                        flexparameters[0, flexparameters.Cols.Count - 1] = "Parameters";
                        if (InspParam.Rows.Count > 0)
                        {
                            for (int i = 0; i < InspParam.Rows.Count; i++)
                            {
                                flexparameters.Cols.Count += 1;
                                flexparameters[0, flexparameters.Cols.Count - 1] = InspParam.Rows[i]["Characterstics"].ToString();
                                flexparameters[1, flexparameters.Cols.Count - 1] = InspParam.Rows[i]["Tolerancemax"].ToString() + "|" + InspParam.Rows[i]["Tolerancemin"].ToString();

                            }
                        }
                        if (Convert.ToDouble(TxtAccqty.Text) > 0)
                        {
                            QQty = Convert.ToDouble(TxtAccqty.Text);
                            for (int k = 0; k < QQty; k++)
                            {
                                flexparameters.Rows.Count += 1;
                                flexparameters[flexparameters.Rows.Count - 1, 1] = "P" + Convert.ToString(k + 1);

                            }
                        }
                        SW.SWRowHeaderNocomp(flexparameters);

                    }

                    else
                    {
                        PnlInspParameters.Visible = false;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
    
        private void TxtCustCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Customer");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDeliveryInsp");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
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

        
 

        

        private void TxtPartcode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (ChkSemiFinished.Checked == false)
                {
                    Callsearch("Part");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDeliveryInsp");
                    FrmV.Show(this);
                }
                else
                {
                    Callsearch("SemiPart");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDeliveryInsp");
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

        private void TxtPartcode_Enter(object sender, EventArgs e)
        {
             
        }

        private void TxtPartcode_Leave(object sender, EventArgs e)
        {
            lblhelp.Visible = false;
        }

        private void TxtPartcode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (ChkSemiFinished.Checked == false)
                    {
                        Callsearch("Part");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDeliveryInsp");
                        FrmV.Show(this);
                    }
                    else
                    {
                        Callsearch("SemiPart");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDeliveryInsp");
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartcode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (ChkSemiFinished.Checked == false)
                {
                    Callsearch("Part");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDeliveryInsp");
                    FrmV.Show(this);
                }
                else
                {
                    Callsearch("SemiPart");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDeliveryInsp");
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

        private void GrdRej_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdRej, 0, 13);
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdRej.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("Reject");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDeliveryInsp");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                if (e.KeyCode == Keys.F2)
                {
                    String ResonCode;
                    ResonCode = Convert.ToString(GrdRej.CurrentRow.Cells[0].Value);
                    SW.STRowDelete(GrdRej);
                    InnerDataDelF2Rej(DtData1, ResonCode);
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdRej.Rows.Insert(GrdRej.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdRej);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdRework_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdRework, 0, 13);
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdRework.CurrentCell.ColumnIndex == 2)
                    {
                        Callsearch("Rework");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDeliveryInsp");
                        FrmV.Show(this);
                    }
                    else if (GrdRework.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("Opcode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDeliveryInsp");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                if (e.KeyCode == Keys.F2)
                {
                    String ResonCode;
                    ResonCode = Convert.ToString(GrdRework.CurrentRow.Cells[0].Value);
                    SW.STRowDelete(GrdRework);
                    InnerDataDelF2Rw(DtData2, ResonCode);
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdRework.Rows.Insert(GrdRework
                        .CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdRework);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDtTable(String InspNo, String FlagType)
        {
            try
            {
                DataTable DT = new DataTable();
                DT = BL.PreDeliveryInspSelect("SelectDt", InspNo, "", "", "", 0, "", "", "", "", "", "");
                int row = DT.Rows.Count;
                if (row> 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        GrdPreDeliveryIns.Rows.Add();
                        GrdPreDeliveryIns.Rows[i].Cells[0].Value = DT.Rows[i]["Character"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[1].Value = DT.Rows[i]["Specification"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[2].Value = DT.Rows[i]["Tolerancemin"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[3].Value = DT.Rows[i]["Tolerancemax"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[4].Value = DT.Rows[i]["Classification"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[5].Value = DT.Rows[i]["Method"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[6].Value = DT.Rows[i]["P1"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[7].Value = DT.Rows[i]["P2"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[8].Value = DT.Rows[i]["P3"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[9].Value = DT.Rows[i]["P4"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[10].Value = DT.Rows[i]["P5"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[11].Value = DT.Rows[i]["P6"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[12].Value = DT.Rows[i]["P7"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[13].Value = DT.Rows[i]["P8"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[14].Value = DT.Rows[i]["P9"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[15].Value = DT.Rows[i]["P10"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[16].Value = DT.Rows[i]["Tolmin"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[17].Value = DT.Rows[i]["Tolmax"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[18].Value = DT.Rows[i]["Remarks"].ToString();
                        if (SW.ChkRepeatDataThree("Tbl_ItemSpecification", "Characterstics", DT.Rows[i]["Character"].ToString(),
                            "Specification", DT.Rows[i]["Specification"].ToString(), "ItemCode", TxtPartcode.Text) == false)
                        {
                            GrdPreDeliveryIns.Rows[i].Cells[0].ReadOnly = true;
                            GrdPreDeliveryIns.Rows[i].Cells[1].ReadOnly = true;
                            GrdPreDeliveryIns.Rows[i].Cells[2].ReadOnly = true;
                            GrdPreDeliveryIns.Rows[i].Cells[3].ReadOnly = true;
                            GrdPreDeliveryIns.Rows[i].Cells[4].ReadOnly = true;
                            GrdPreDeliveryIns.Rows[i].Cells[5].ReadOnly = true;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayHeaderTable(String InspNo, String FlagType)
        {
            try
            {
                DataTable DT = new DataTable();
                DT = BL.PreDeliveryInspSelect("SelectHd", InspNo, SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text, "", 0, "", "", "", "", "", "");
                int row = DT.Rows.Count;
                if (row> 0)
                {
                    TxtAccYear.Text = DT.Rows[0]["Accyear"].ToString();
                    TxtInsdt.Text = (Convert.ToDateTime(DT.Rows[0]["InspDt"]).ToString("dd/MM/yyyy"));
                    TxtPartcode.Text = DT.Rows[0]["PartNo"].ToString();
                    TxtCustPart.Text = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", DT.Rows[0]["PartNo"].ToString());
                    TxtPartname.Text = DT.Rows[0]["PartName"].ToString();                  
                    txtTotQty.Text = DT.Rows[0]["TotalQty"].ToString();
                    TxtAccqty.Text = DT.Rows[0]["AcceptedQty"].ToString();
                    TxtCondAcptQty.Text = DT.Rows[0]["ConAcceptedQty"].ToString();
                    TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                    TxtRejQty.Text = DT.Rows[0]["RejectedQty"].ToString();
                    if (TxtRejQty.Text == "")
                    {
                    }
                    else
                    {
                        BtnRej.Enabled = true;
                    }
                    TxtReworkqty.Text = DT.Rows[0]["ReworkQty"].ToString();
                    if (TxtReworkqty.Text == "")
                    {
                    }
                    else
                    {
                        BtnRework.Enabled = true;
                    }
                    txtLotQty.Text = DT.Rows[0]["LotSize"].ToString();
                    TxtInsBy.Text = DT.Rows[0]["InspBy"].ToString();
                    TxtAppBy.Text = DT.Rows[0]["ApproveBy"].ToString();
                    TxtRemark.Text = DT.Rows[0]["Remarks"].ToString();
                    TxtLocationCode.Text = DT.Rows[0]["LocationCode"].ToString();
                    TxtLocationName.Text = SW.SWGetTblFld("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text, "", "", "", "");
                    TxtSampQty.Text = DT.Rows[0]["SampleQty"].ToString();
                    CmbType.Text = DT.Rows[0]["InspType"].ToString();
                    if (DT.Rows[0]["CertNo1"].ToString() == "")
                    {
                        TxtCert1.Text = "";
                    }
                    else
                    {
                        TxtCert1.Text = DT.Rows[0]["CertNo1"].ToString();
                    }
                    if (DT.Rows[0]["CertNo2"].ToString() == "")
                    {
                        TxtCert2.Text = "";
                    }
                    else
                    {
                        TxtCert2.Text = DT.Rows[0]["CertNo2"].ToString();
                    }
                    if (DT.Rows[0]["CertNo3"].ToString() == "")
                    {
                        TxtCert3.Text = "";
                    }
                    else
                    {
                        TxtCert3.Text = DT.Rows[0]["CertNo3"].ToString();
                    }
                    if (DT.Rows[0]["CertNo4"].ToString() == "")
                    {
                        TxtCert4.Text = "";
                    }
                    else
                    {
                        TxtCert4.Text = DT.Rows[0]["CertNo4"].ToString();
                    }
                    if (DT.Rows[0]["CertNo5"].ToString() == "")
                    {
                        TxtCert5.Text = "";
                    }
                    else
                    {
                        TxtCert5.Text = DT.Rows[0]["CertNo5"].ToString();
                    }
                    if (DT.Rows[0]["SemiFinished"].ToString() == "1")
                    {
                        ChkSemiFinished.Checked = true;
                    }
                    else
                    {
                        ChkSemiFinished.Checked = false;
                    }
                    TxtMGrnno.Text = DT.Rows[0]["Mgrnno"].ToString();
                    TxtMItemCode.Text = DT.Rows[0]["Mitemcode"].ToString();
                    CboDisAssemble.Text = DT.Rows[0]["Disassemble"].ToString();
                    txtFinalInspNo.Text = DT.Rows[0]["FinalInspNo"].ToString();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayRwTable(String FlagType, String InspNo)
        {
            try
            {
                DtData2 = BL.PreDeliveryInspSelect(FlagType, InspNo, "", "", "", 0, "", "", "", "", "", "");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        public void DisplaySlNo(String FlagType, String InspNo)
        {
            try
            {
                DtData5 = BL.PreDeliveryInspSelect(FlagType, InspNo, "", "", "", 0, "", "", "", "", "", "");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayParameter(string PartNo)
        {
            DataTable DT = new DataTable();
            DT = BL.PreDeliveryInspSelect("ParamSelect", "", "", "", "", 0, PartNo, "", "", "", "", "");
            int row = DT.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdPreDeliveryIns.Rows.Add();
                    GrdPreDeliveryIns.Rows[i].Cells[6].Value = DT.Rows[i]["P1"].ToString();
                    GrdPreDeliveryIns.Rows[i].Cells[7].Value = DT.Rows[i]["P2"].ToString();
                    GrdPreDeliveryIns.Rows[i].Cells[8].Value = DT.Rows[i]["P3"].ToString();
                    GrdPreDeliveryIns.Rows[i].Cells[9].Value = DT.Rows[i]["P4"].ToString();
                    GrdPreDeliveryIns.Rows[i].Cells[10].Value = DT.Rows[i]["P5"].ToString();
                    GrdPreDeliveryIns.Rows[i].Cells[11].Value = DT.Rows[i]["P6"].ToString();
                    GrdPreDeliveryIns.Rows[i].Cells[12].Value = DT.Rows[i]["P7"].ToString();
                    GrdPreDeliveryIns.Rows[i].Cells[13].Value = DT.Rows[i]["P8"].ToString();
                    GrdPreDeliveryIns.Rows[i].Cells[14].Value = DT.Rows[i]["P9"].ToString();
                    GrdPreDeliveryIns.Rows[i].Cells[15].Value = DT.Rows[i]["P10"].ToString();
                    GrdPreDeliveryIns.Rows[i].Cells[16].Value = DT.Rows[i]["Tolmin"].ToString();
                    GrdPreDeliveryIns.Rows[i].Cells[17].Value = DT.Rows[i]["Tolmax"].ToString();
                    GrdPreDeliveryIns.Rows[i].Cells[18].Value = DT.Rows[i]["Remarks"].ToString();
                }
            }
        }
        public void DisplayPartSpecNew(string FinalinspNo)
        {
            try
            {
               
                    SqlConnection con;
                    con = SW.SwotConnection();
                    DataSet ds = new DataSet();
                    SqlDataAdapter sda = new SqlDataAdapter("select * from Tbl_FinalInspDt where InspNo ='" + FinalinspNo + "'", con);
                    sda.Fill(ds, "Tbl_FinalInspDt");
                    int row = ds.Tables[0].Rows.Count;
                    GrdPreDeliveryIns.Rows.Clear();
                    for (int i = 0; i < row; i++)
                    {
                        GrdPreDeliveryIns.Rows.Add();
                        GrdPreDeliveryIns.Rows[i].Cells[0].Value = ds.Tables[0].Rows[i]["Characterstics"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[1].Value = ds.Tables[0].Rows[i]["Specification"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[2].Value = ds.Tables[0].Rows[i]["Tolerancemin"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[3].Value = ds.Tables[0].Rows[i]["ToleranceMax"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[4].Value = ds.Tables[0].Rows[i]["Classification"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[5].Value = ds.Tables[0].Rows[i]["Method"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[6].Value = ds.Tables[0].Rows[i]["P1"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[7].Value = ds.Tables[0].Rows[i]["P2"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[8].Value = ds.Tables[0].Rows[i]["P3"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[9].Value = ds.Tables[0].Rows[i]["P4"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[10].Value = ds.Tables[0].Rows[i]["P5"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[11].Value = ds.Tables[0].Rows[i]["P6"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[12].Value = ds.Tables[0].Rows[i]["P7"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[13].Value = ds.Tables[0].Rows[i]["P8"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[14].Value = ds.Tables[0].Rows[i]["P9"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[15].Value = ds.Tables[0].Rows[i]["P10"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[16].Value = ds.Tables[0].Rows[i]["Tolmin"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[17].Value = ds.Tables[0].Rows[i]["Tolmax"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[18].Value = ds.Tables[0].Rows[i]["Remarks"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[0].ReadOnly = true;
                        GrdPreDeliveryIns.Rows[i].Cells[1].ReadOnly = true;
                        GrdPreDeliveryIns.Rows[i].Cells[2].ReadOnly = true;
                        GrdPreDeliveryIns.Rows[i].Cells[3].ReadOnly = true;
                        GrdPreDeliveryIns.Rows[i].Cells[4].ReadOnly = true;
                        GrdPreDeliveryIns.Rows[i].Cells[5].ReadOnly = true;
                    }
               
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayPartSpec(string PartNo)
        {
            try
            {
                String Type = "";
                Type = SW.SWGet_Name("MainGroup", "ViwItemDetails", "ItemCode", PartNo);
                if (Type != "SF")
                {
                    SqlConnection con;
                    con = SW.SwotConnection();
                    DataSet ds = new DataSet();
                    SqlDataAdapter sda = new SqlDataAdapter("select * from Tbl_ItemSpecification where ItemCode ='" + PartNo + "'", con);
                    sda.Fill(ds, "Tbl_ItemSpecification");
                    int row = ds.Tables[0].Rows.Count;
                    GrdPreDeliveryIns.Rows.Clear();
                    for (int i = 0; i < row; i++)
                    {
                        GrdPreDeliveryIns.Rows.Add();
                        GrdPreDeliveryIns.Rows[i].Cells[0].Value = ds.Tables[0].Rows[i]["Characterstics"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[1].Value = ds.Tables[0].Rows[i]["Specification"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[2].Value = ds.Tables[0].Rows[i]["Tolerancemin"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[3].Value = ds.Tables[0].Rows[i]["ToleranceMax"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[4].Value = ds.Tables[0].Rows[i]["Criticality"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[5].Value = ds.Tables[0].Rows[i]["MethodCheck"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[0].ReadOnly = true;
                        GrdPreDeliveryIns.Rows[i].Cells[1].ReadOnly = true;
                        GrdPreDeliveryIns.Rows[i].Cells[2].ReadOnly = true;
                        GrdPreDeliveryIns.Rows[i].Cells[3].ReadOnly = true;
                        GrdPreDeliveryIns.Rows[i].Cells[4].ReadOnly = true;
                        GrdPreDeliveryIns.Rows[i].Cells[5].ReadOnly = true;
                    }
                }
                else
                {
                    SqlConnection con;
                    con = SW.SwotConnection();
                    DataSet ds = new DataSet();
                    SqlDataAdapter sda = new SqlDataAdapter("select * from Tbl_FlowProcessInner where RetItemCode='" + PartNo + "'", con);
                    sda.Fill(ds, "Tbl_FlowProcessInner");
                    int row = ds.Tables[0].Rows.Count;
                    GrdPreDeliveryIns.Rows.Clear();
                    for (int i = 0; i < row; i++)
                    {
                        GrdPreDeliveryIns.Rows.Add();
                        GrdPreDeliveryIns.Rows[i].Cells[0].Value = ds.Tables[0].Rows[i]["Characters"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[1].Value = ds.Tables[0].Rows[i]["Specification"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[2].Value = ds.Tables[0].Rows[i]["TolMinimum"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[3].Value = ds.Tables[0].Rows[i]["TolMaximum"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[4].Value = ds.Tables[0].Rows[i]["Classification"].ToString();
                        GrdPreDeliveryIns.Rows[i].Cells[5].Value = ds.Tables[0].Rows[i]["MethOfCheck"].ToString();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayJobcardTable( String FlagType,string InspNo)
        {
            try
            {
                DtData3 = BL.PreDeliveryInspSelect(FlagType, InspNo, "", "", "", 0, "", "", "", "", "", "");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FillInnerGrid2(DataTable DataTab, string st)
        {
            try
            {
                string str = null;
                str = DataTab.ToString();
                if (st == "DtData1")
                {
                    GrdRej.Rows.Clear();
                    int inti = 0;
                    int intj = 0;
                    intj = DataTab.Rows.Count;
                    int intr = 0;
                    intr = 0;
                    for (inti = 0; inti <= intj - 1; inti++)
                    {
                        if ((DtData1.Rows[inti]["FinalInspNo"].ToString() == txtFinalInspNo.Text) && (DtData1.Rows[inti]["Jobcardno"].ToString() == TxtRJjobcard.Text))
                        {

                            GrdRej.Rows.Add();
                            GrdRej.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["ReasonCode"].ToString();
                            GrdRej.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["ReasonName"].ToString();
                            GrdRej.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["Qty"].ToString();
                            GrdRej.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["Type"].ToString();
                            intr += 1;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void FillInnerGrid2New(DataTable DataTab, string st)
        {
            try
            {
                string str = null;
                str = DataTab.ToString();
                if (st == "DtData1")
                {
                    GrdRej.Rows.Clear();
                    int inti = 0;
                    int intj = 0;
                    intj = DataTab.Rows.Count;
                    int intr = 0;
                    intr = 0;
                    for (inti = 0; inti <= intj - 1; inti++)
                    {
                        if ((DtData1.Rows[inti]["InspNo"].ToString() == TxtLocationCode.Text + TxtInsNo.Text + "/" + TxtAccYear.Text.Trim()) && (DtData1.Rows[inti]["Jobcardno"].ToString() == TxtRJjobcard.Text))
                        {

                            GrdRej.Rows.Add();
                            GrdRej.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["ReasonCode"].ToString();
                            GrdRej.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["ReasonName"].ToString();
                            GrdRej.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["Qty"].ToString();
                            GrdRej.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["Type"].ToString();
                            intr += 1;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void FillInnerGrid1new(DataTable DataTab, string st)
        {
            try
            {
                string str = null;
                str = DataTab.ToString();
                if (st == "DtData2")
                {
                    GrdRework.Rows.Clear();
                    int inti = 0;
                    int intj = 0;
                    intj = DataTab.Rows.Count;
                    int intr = 0;
                    intr = 0;
                    for (inti = 0; inti <= intj - 1; inti++)
                    {
                        if ((DtData2.Rows[inti]["FinalInspNo"].ToString() == txtFinalInspNo.Text) && (DtData2.Rows[inti]["Jobcardno"].ToString() == TxtRWjobcard.Text))
                        {
                            txtAssPartNo.Text = DataTab.Rows[inti]["AssPartNo"].ToString();
                            GrdRework.Rows.Add();
                            GrdRework.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["OPCode"].ToString();
                            GrdRework.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["OPName"].ToString();
                            GrdRework.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["ReasonCode"].ToString();
                            GrdRework.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["ReasonName"].ToString();
                            GrdRework.Rows[intr].Cells[4].Value = DataTab.Rows[inti]["Qty"].ToString();
                            GrdRework.Rows[intr].Cells[5].Value = DataTab.Rows[inti]["TobeProduceTo"].ToString();


                            intr += 1;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FillInnerGrid1(DataTable DataTab, string st)
        {
            try
            {
                string str = null;
                str = DataTab.ToString();
                if (st == "DtData2")
                {
                    GrdRework.Rows.Clear();
                    int inti = 0;
                    int intj = 0;
                    intj = DataTab.Rows.Count;
                    int intr = 0;
                    intr = 0;
                    for (inti = 0; inti <= intj - 1; inti++)
                    {
                        if ((DtData2.Rows[inti]["InspNo"].ToString() == TxtLocationCode.Text + TxtInsNo.Text + "/" + TxtAccYear.Text.Trim()) && (DtData2.Rows[inti]["Jobcardno"].ToString() == TxtRWjobcard.Text))
                        {
                            txtAssPartNo.Text = DataTab.Rows[inti]["AssPartNo"].ToString();
                            GrdRework.Rows.Add();
                            GrdRework.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["OPCode"].ToString();
                            GrdRework.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["OPName"].ToString();
                            GrdRework.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["ReasonCode"].ToString();
                            GrdRework.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["ReasonName"].ToString();
                            GrdRework.Rows[intr].Cells[4].Value = DataTab.Rows[inti]["Qty"].ToString();
                            GrdRework.Rows[intr].Cells[5].Value = DataTab.Rows[inti]["TobeProduceTo"].ToString();


                            intr += 1;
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
                //GrdJobcard.Rows.Clear();
                string str = null;
                str = DataTab.ToString();
                if (st == "DtData3")
                {
                    GrdJobcard.Rows.Clear();
                    int inti = 0;
                    int intj = 0;
                    intj = DataTab.Rows.Count;
                    int intr = 0;
                    intr = 0;
                    for (inti = 0; inti <= intj - 1; inti++)
                    {
                        if ((DtData3.Rows[inti]["InspNo"].ToString() == TxtLocationCode.Text + "" + TxtInsNo.Text + "/" + TxtAccYear.Text))
                        {
                            GrdJobcard.Rows.Add();
                            GrdJobcard.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["JobCardNo"].ToString();
                            GrdJobcard.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["JobCardQty"].ToString();
                            GrdJobcard.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["AcceptedQty"].ToString();
                            GrdJobcard.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["ConAcceptedQty"].ToString();
                            GrdJobcard.Rows[intr].Cells[4].Value = DataTab.Rows[inti]["RejQty"].ToString();
                            GrdJobcard.Rows[intr].Cells[6].Value = DataTab.Rows[inti]["RwQty"].ToString();
                            GrdJobcard.Rows[intr].Cells[9].Value = DataTab.Rows[inti]["Batchno"].ToString();
                            intr += 1;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void FillInnerGrid(DataTable DataTab, string st)
        {
            try
            {
                //GrdJobcard.Rows.Clear();
                string str = null;
                str = DataTab.ToString();
                if (st == "DtData3")
                {
                    GrdJobcard.Rows.Clear();
                    int inti = 0;
                    int intj = 0;
                    intj = DataTab.Rows.Count;
                    int intr = 0;
                    intr = 0;
                    for (inti = 0; inti <= intj - 1; inti++)
                    {
                        if ((DtData3.Rows[inti]["FinalInspNo"].ToString() == txtFinalInspNo.Text))
                        {
                            GrdJobcard.Rows.Add();
                            GrdJobcard.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["JobCardNo"].ToString();
                            GrdJobcard.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["JobCardQty"].ToString();
                            GrdJobcard.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["AcceptedQty"].ToString();
                            GrdJobcard.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["ConAcceptedQty"].ToString();
                            GrdJobcard.Rows[intr].Cells[4].Value = DataTab.Rows[inti]["RejQty"].ToString();
                            GrdJobcard.Rows[intr].Cells[6].Value = DataTab.Rows[inti]["RwQty"].ToString();
                            GrdJobcard.Rows[intr].Cells[9].Value = DataTab.Rows[inti]["Batchno"].ToString();   
                            intr += 1;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayMGrnno(String FlagType, string InspNo)
        {
            try
            {
                DtData6 = BL.PreDeliveryInspSelect(FlagType, InspNo, "", "", "", 0, "", "", "", "", "", "");
                int row = DtData6.Rows.Count;

                if (row > 0)
                {
                    GrdMGrnno.Rows.Fixed = 1;
                    GrdMGrnno.DataSource = DtData6;
                    SW.SWRowHeaderNoComp(GrdMGrnno);

                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayRejectTable(String FlagType,string InspNo)
        {
            try  
            {
                DtData1 = BL.PreDeliveryInspSelect(FlagType, InspNo, "", "", "", 0, "", "", "", "", "", "");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInsdt_KeyPress(object sender, KeyPressEventArgs e)
        {

             e.Handled = true;

                //try
                //{

                //    e.Handled = false;
                //    int keyascii = 0;
                //    keyascii = Convert.ToInt32(e.KeyChar);
                //    if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                //    {
                //        if (SW.SWDateChar(keyascii) != 0)
                //        {
                //            e.Handled = true;
                //            SW.SWDate(keyascii, TxtInsdt);
                //        }
                //        else
                //        {
                //            e.Handled = true;
                //        }
                //    }
                //    else
                //    {
                //        e.Handled = false;
                //    }
             
                //}
                //catch (Exception ex)
                //{
                //    MessageBox.Show(ex.Message.ToString());
                //}

        }

        private void TxtDcdt_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        

        private void Dtp1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtInsdt.Text = Convert.ToDateTime(Dtp1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        
        private void Dtp3_ValueChanged(object sender, EventArgs e)
        {
            
        }

        private void TxtInsdt_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(label1, lblDt, 0);
                lblDt.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInsdt_Leave(object sender, EventArgs e)
        {
            try
            {
                lblDt.Visible = false;
                if (TxtInsdt.Text != "")
                {
                    if (TxtInsdt.Text.Length < 10)
                    {
                        SW.IsDate(TxtInsdt.Text);
                        TxtInsdt.Clear();
                        TxtInsdt.Focus();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

       

        
         
     
        
        private void VisibleStatus()
        {
            //try
            //{
            //    foreach (Control ReadOblyFl in this.Controls)
            //    {
            //        if (ReadOblyFl is TextBox)
            //            ((TextBox)ReadOblyFl).Visible = false;
            //        if (ReadOblyFl is Label)
            //            ((Label)ReadOblyFl).Visible = false;
            //        if (ReadOblyFl is ComboBox)
            //            ((ComboBox)ReadOblyFl).Visible = false;
            //        if (ReadOblyFl is DateTimePicker)
            //            ((DateTimePicker)ReadOblyFl).Visible = false;
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void ControlVisible()
        {
            //try
            //{
            //    foreach (Control ReadOblyFl in this.Controls)
            //    {
            //        if (ReadOblyFl is TextBox)
            //            ((TextBox)ReadOblyFl).Visible = true;
            //        if (ReadOblyFl is Label)
            //            ((Label)ReadOblyFl).Visible = true;
            //        if (ReadOblyFl is ComboBox)
            //            ((ComboBox)ReadOblyFl).Visible = true;
            //        if (ReadOblyFl is DateTimePicker)
            //            ((DateTimePicker)ReadOblyFl).Visible = true;
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void BtnRej_Click(object sender, EventArgs e)
        {
            try
            {
                digit();
                if (Convert.ToDouble(TxtRejQty.Text) > 0)
                {
                    TxtRejPartNo.Text = TxtPartcode.Text;
                    TxtRejPartName.Text = TxtPartname.Text;
                    TxtRejInspNo.Text = TxtInsNo.Text;
                    TxtRejInspDt.Text = TxtInsdt.Text;
                    TxtQty.Text = TxtRejQty.Text;

                    Double _Po;
                    _Po = Convert.ToDouble(TxtRejQty.Text);
                    if (_Po == 0)
                    {
                        MessageBox.Show("Rejected Quantity should not be Zero");
                        GrpRej.Visible = false;
                        TxtRejQty.Text = "";
                    }
                    else
                    {
                        if (BtnSubmit.Text == "&Submit")
                        {
                            if (DtData1.Rows.Count >= 1)
                            {
                                FillInnerGrid2(DtData1, "DtData1");
                            }
                        }
                        else
                        {
                            if (DtData1.Rows.Count >= 1)
                            {
                                FillInnerGrid2New(DtData1, "DtData1");
                            }
                        }
                        VisibleStatus();
                        BtnRework.Visible = false;
                        BtnJobcard.Visible = false;
                        BtnRej.Visible = false;
                        GrpRej.Visible = true;
                        GrpRej.Width = 637;
                        GrpRej.Height = 315;
                        GrpRej.Left = (this.Width / 2) - (GrpRej.Width / 2);
                        GrpRej.Top = (this.Height / 3) - (GrpRej.Height / 3);
                        GrdPreDeliveryIns.Visible = false;
                        GrpJob.Visible = false;
                        GrpRewrk.Visible = false;
                        PnlInspParameters.Visible = false;
                        flexparameters.Visible = false;
                        GrdRecInsp.Visible = false;
                        Dtp1.Visible = false;
                        BtnokRej.Visible = true;
                        LblDelRow.Visible = false;
                        BtnCancelrej.Visible = true;
                        groupBox1.Visible = false;
                        groupBox2.Visible = false;
                        groupBox3.Visible = false;
                        lblRowIns.Visible = false;
                        LblDelRow.Visible = false;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString());
            }
        }

        private void digit()
        {
            try
            {              
                if (TxtJobQty.Text == "") TxtJobQty.Text = "0";
                if (TxtReworkqty.Text == "") TxtReworkqty.Text = "0";
                if (txtLotQty.Text == "") txtLotQty.Text = "0";
                if (TxtAccqty.Text == "") TxtAccqty.Text = "0";
                if (TxtCondAcptQty.Text == "") TxtCondAcptQty.Text = "0";                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        private void BtnRework_Click(object sender, EventArgs e)
        {
            try
            {
                digit();
                if (Convert.ToDouble(TxtReworkqty.Text) > 0)
                {
                    TxtRwPartNo.Text = TxtPartcode.Text;
                    TxtRwPartName.Text = TxtPartname.Text;
                    TxtRwInspNo.Text = TxtInsNo.Text;
                    TxtRwInspDt.Text = TxtInsdt.Text;
                    TxtReQty.Text = TxtReworkqty.Text;

                    Double _Po;
                    _Po = Convert.ToDouble(TxtReworkqty.Text);
                    if (_Po == 0)
                    {

                        MessageBox.Show("Rework Quantity should not be Zero");
                        GrpRewrk.Visible = false;
                        TxtReworkqty.Text = "";
                    }
                    else
                    {
                        if (BtnSubmit.Text == "&Submit")
                        {
                            if (DtData2.Rows.Count >= 1)
                            {
                                FillInnerGrid1new(DtData2, "DtData2");
                            }
                        }
                        else
                        {
                            if (DtData2.Rows.Count >= 1)
                            {
                                FillInnerGrid1(DtData2, "DtData2");
                            }
                        }

                        VisibleStatus();
                        PnlInspParameters.Visible = false;
                        flexparameters.Visible = false;
                        GrdRecInsp.Visible = false;
                        BtnJobcard.Visible = false;
                        BtnRework.Visible = false;
                        BtnRej.Visible = false;
                        GrdPreDeliveryIns.Visible = false;
                        GrpRej.Visible = false;
                        GrpRewrk.Visible = true;
                        GrpRewrk.Width = 900;
                        GrpRewrk.Height = 325;
                        GrpRewrk.Left = (this.Width / 2) - (GrpRewrk.Width / 2);
                        GrpRewrk.Top = (this.Height / 3) - (GrpRewrk.Height / 3);
                        GrpJob.Visible = false;
                        Dtp1.Visible = false;
                        BtnOkRW.Visible = true;
                        BtnCancelRw.Visible = true;
                        LblDelRow.Visible = false;
                        groupBox1.Visible = false;
                        groupBox2.Visible = false;
                        groupBox3.Visible = false;
                        lblRowIns.Visible = false;
                        LblDelRow.Visible = false;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInsBy_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(lbls5, LblHelpApp, 0);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInsBy_Leave(object sender, EventArgs e)
        {
            LblHelpApp.Visible = false;
        }
        
        private void TxtInsBy_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int KeyDown = (int)Keys.F1;
                if ((int)e.KeyCode == KeyDown)
                {
                    Callsearch("InsBy");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDeliveryInsp");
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

        private void TxtInsBy_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                Callsearch("InsBy");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDeliveryInsp");
                FrmV.Show(this);
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInsBy_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("InsBy");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDeliveryInsp");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAppBy_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("AppBy");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDeliveryInsp");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAppBy_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtAppBy, LblHelpApp, 1);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAppBy_Leave(object sender, EventArgs e)
        {
            LblHelpApp.Visible = false;
        }  
      
        private void TxtAppBy_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int KeyDown = (int)Keys.F1;
                if ((int)e.KeyCode == KeyDown)
                {
                    Callsearch("AppBy");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDeliveryInsp");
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

        private void TxtAppBy_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                Callsearch("AppBy");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDeliveryInsp");
                FrmV.Show(this);
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLot_TextChanged(object sender, EventArgs e)
        {
             
        }

        private void TxtRejQty_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    digit();
                    if (TxtRejQty.Text != "")
                    {
                        if (Convert.ToDouble(TxtRejQty.Text) > 0)
                        {
                            BtnRej.Enabled = true;
                        }
                        else
                        {
                            BtnRej.Enabled = false;
                            GrdRej.Rows.Clear();
                            DtData1.Rows.Clear();
                        }
                    }
                    else
                    {
                        BtnRej.Enabled = false;
                        GrdRej.Rows.Clear();
                        DtData1.Rows.Clear();
                    }
                    if (TxtRejQty.Text == "0")
                    {
                        DtData1.Rows.Clear();
                        GrdRej.Rows.Clear();
                    }
                    if (TxtReworkqty.Text == "0")
                    {
                        DtData2.Rows.Clear();
                        GrdRework.Rows.Clear();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtReworkqty_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    digit();

                    //double dLot;
                    //dLot = Convert.ToDouble(txtLotQty.Text) - Convert.ToDouble(TxtAccqty.Text) - Convert.ToDouble(TxtReworkqty.Text);

                    //  TxtRejQty.Text = dLot.ToString();               
                    if (TxtReworkqty.Text != "")
                    {
                        if (Convert.ToDouble(TxtReworkqty.Text) > 0)
                        {
                            BtnRework.Enabled = true;
                        }
                        else
                        {
                            BtnRework.Enabled = false;
                            GrdRework.Rows.Clear();
                            DtData2.Rows.Clear();
                        }
                    }
                    else
                    {
                        BtnRework.Enabled = false;
                        GrdRework.Rows.Clear();
                        DtData2.Rows.Clear();
                    }
                    if (TxtRejQty.Text == "0")
                    {
                        DtData1.Rows.Clear();
                        GrdRej.Rows.Clear();
                    }
                    if (TxtReworkqty.Text == "0")
                    {
                        DtData2.Rows.Clear();
                        GrdRework.Rows.Clear();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdPreDeliveryIns_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdPreDeliveryIns, 0, 13);
                }
                if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdPreDeliveryIns);
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdPreDeliveryIns.Rows.Insert(GrdPreDeliveryIns.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdPreDeliveryIns);
                SW.CopyAndPaste(GrdPreDeliveryIns, e);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLot_KeyPress(object sender, KeyPressEventArgs e)
        {
             
        }

        private void TxtRejQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;            
        }
        
        private void TxtReworkqty_KeyPress(object sender, KeyPressEventArgs e)
        {           
            e.Handled = true;
        }

        private void TxtTotqty_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }  
     
        private void TxtCustname_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtPartname_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbType_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void cmboCmpt_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbSkip_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtAccqty_TextChanged(object sender, EventArgs e)
        {
            try
            {
                digit();
                if (txtLotQty.Text != "")
                {
                    if (Convert.ToDouble(txtLotQty.Text) > 0)
                    {
                        BtnJobcard.Enabled = true;
                    }
                    else
                    {
                        BtnJobcard.Enabled = false;
                        GrdJobcard.Rows.Clear();
                        DtData3.Rows.Clear();
                    }
                }
                else
                {
                    BtnJobcard.Enabled = false;
                    DtData3.Rows.Clear();
                    GrdJobcard.Rows.Clear();

                }
                if (TxtRejQty.Text == "0")
                {
                    DtData1.Rows.Clear();
                    GrdRej.Rows.Clear();
                }
                if (TxtReworkqty.Text == "0")
                {
                    DtData2.Rows.Clear();
                    GrdRework.Rows.Clear();
                }
                DisplayDynamicPara(TxtAccqty.Text);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInsNo_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtInsNo.Text != "")
                {
                    if (StrAction == "New")
                    {
                        if (SW.ChkRepeatData("Tbl_PreDeliveryInspHd", "InspNo", TxtLocationCode.Text + TxtInsNo.Text + "/" + TxtAccYear.Text) == false)
                        {
                            TxtInsNo.Text = "";
                            TxtInsNo.Focus();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdJobcard_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdJobcard, 0, 13);
                }
                if (GrdJobcard.CurrentCell.ColumnIndex == 0)
                {
                    if ((int)e.KeyCode == keyCode)
                    {
                        if (ChkSemiFinished.Checked == false)
                        {
                            Callsearch("JobCard");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDeliveryInsp");
                            FrmV.Show(this);
                        }
                        else
                        {
                            Callsearch("SemiJobCard");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDeliveryInsp");
                            FrmV.Show(this);
                        }
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                if (e.KeyCode == Keys.F2)
                {
                    String JobcardNo;
                    JobcardNo = Convert.ToString(GrdJobcard.CurrentRow.Cells[0].Value);
                    SW.STRowDelete(GrdJobcard);
                    InnerDataDelF2Job(DtData5, JobcardNo);
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdJobcard.Rows.Insert(GrdJobcard.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdJobcard);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbType_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int ascii = Convert.ToInt16(e.KeyCode);
                if (ascii != 38 && ascii != 40)
                {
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

        private void CmbSkip_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int ascii = Convert.ToInt16(e.KeyCode);
                if (ascii != 38 && ascii != 40)
                {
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

        private void cmboCmpt_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void FrmFinalInsp_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar == 13)
                {
                    SW.SWFormKeyPress(this, e.KeyChar);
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

        private bool ChkInnerGridQtyChk(DataTable DataTab, String Msg, Double RecQty)
        {
            Double InnerQty = 0;
            bool StrFlag = true;
            try
            {
                StrFlag = true;

                int inti = 0;
                int intj = 0;
                intj = DataTab.Rows.Count;
                InnerQty = 0;
                int intr = 0;
                intr = 0;
                for (inti = 0; inti <= intj - 1; inti++)
                {
                    if ((DataTab.Rows[inti]["InspNo"].ToString() == TxtLocationCode.Text + TxtInsNo.Text + "/" + TxtAccYear.Text.Trim()))
                    {
                        InnerQty = InnerQty + Convert.ToDouble(DataTab.Rows[inti]["Qty"].ToString());
                        intr += 1;
                    }
                }
                if (RecQty != InnerQty)
                {
                    MessageBox.Show(Msg + " Quantity and Inner Grid Quantity Mismatch", SW.strCompanyName);
                    StrFlag = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
            return StrFlag;
        }



        private bool ChkInnerJobCard(DataTable DataTab, String Msg, Double RecQty)
        {
            Double InnerQty = 0;
            bool StrFlag = true;
            try
            {
                StrFlag = true;

                int inti = 0;
                int intj = 0;
                intj = DataTab.Rows.Count;
                InnerQty = 0;
                int intr = 0;
                intr = 0;
                for (inti = 0; inti <= intj - 1; inti++)
                {
                    if ((DataTab.Rows[inti]["InspNo"].ToString() == TxtLocationCode.Text + TxtInsNo.Text + "/" + TxtAccYear.Text.Trim()))
                    {
                        InnerQty = InnerQty + Convert.ToDouble(DataTab.Rows[inti]["JobCardQty"].ToString());
                        intr += 1;
                    }
                }
                if (RecQty != InnerQty)
                {
                    MessageBox.Show(Msg + " and Inner Grid Quantity Mismatch", SW.strCompanyName);
                    StrFlag = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
            return StrFlag;
        }


        private bool ChkInnerJobCard1(DataTable DataTab, String Msg, Double RecQty)
        {
            Double InnerQty = 0;
            bool StrFlag = true;
            try
            {
                StrFlag = true;

                int inti = 0;
                int intj = 0;
                intj = DataTab.Rows.Count;
                InnerQty = 0;
                int intr = 0;
                intr = 0;
                for (inti = 0; inti <= intj - 1; inti++)
                {
                    if ((DataTab.Rows[inti]["InspNo"].ToString() == TxtLocationCode.Text + TxtInsNo.Text + "/" + TxtAccYear.Text.Trim()))
                    {
                        InnerQty = InnerQty + Convert.ToDouble(DataTab.Rows[inti]["AcceptedQty"].ToString());
                        intr += 1;
                    }
                }
                if (RecQty != InnerQty)
                {
                    MessageBox.Show(Msg + " and Inner Grid Quantity Mismatch", SW.strCompanyName);
                    StrFlag = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
            return StrFlag;
        }
        private void InnerDataDelRej(DataTable DT1)
        {
            try
            {
                String InspectionNo = Convert.ToString(TxtLocationCode.Text + TxtInsNo.Text + "/" + TxtAccYear.Text);
                String jobcardrej = Convert.ToString(TxtRJjobcard.Text);
                int j = 0;
                j = DT1.Rows.Count;

                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData1.Rows[j - 1][0].ToString() == InspectionNo) && (DtData1.Rows[j - 1]["jobcardno"].ToString() == jobcardrej))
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

        private void InnerDataDelF2Rej(DataTable DT1, String ReasonCode)
        {
            try
            {
                string VntInspNo = Convert.ToString(TxtLocationCode.Text + TxtInsNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;

                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData1.Rows[j - 1][0].ToString() == VntInspNo) && (DtData1.Rows[j - 1][1].ToString() == ReasonCode))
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

        private void InnerDataDelRw(DataTable DT1)
        {
            try
            {
                String InspectionNo = Convert.ToString(TxtLocationCode.Text + TxtInsNo.Text + "/" + TxtAccYear.Text);
                String jobcardno1 = Convert.ToString(TxtRWjobcard.Text);
                int j = 0;
                j = DT1.Rows.Count;

                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData2.Rows[j - 1][0].ToString() == InspectionNo) && (DtData2.Rows[j - 1]["jobcardno"].ToString() == jobcardno1))
                        {
                            DtData2.Rows.Remove(DtData2.Rows[j - 1]);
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

        private void InnerDataDelF2Rw(DataTable DT1, String ReasonCode)
        {
            try
            {
                string VntInspNo = Convert.ToString(TxtLocationCode.Text + TxtInsNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData2.Rows[j - 1][0].ToString() == VntInspNo) && (DtData2.Rows[j - 1][1].ToString() == ReasonCode))
                        {
                            DtData2.Rows.Remove(DtData2.Rows[j - 1]);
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

        private void InnerDataDelJob(DataTable DT1)
        {
            try
            {
                String InspectionNo = Convert.ToString(TxtLocationCode.Text + TxtInsNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;

                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData3.Rows[j - 1][0].ToString() == InspectionNo))
                        {
                            DtData3.Rows.Remove(DtData3.Rows[j - 1]);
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

        private void InnerDataDelF2Job(DataTable DT1, String JobCardNo)
        {
            try
            {
                string VntInspNo = Convert.ToString(TxtLocationCode.Text + TxtInsNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData5.Rows[j - 1][0].ToString() == VntInspNo) && (DtData5.Rows[j - 1][1].ToString() == JobCardNo))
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



        private void InnerDataDelMainSl(DataTable DT1, string InspNo, string JobCardNo)
        {
            try
            {
                string EntryNo = Convert.ToString(TxtLocationCode.Text + "" + TxtInsNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if (DtData5.Rows[j - 1]["InspNo"].ToString() == EntryNo && DtData5.Rows[j - 1]["JobCardNo"].ToString() == JobCardNo)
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



        private void TxtAccYear_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtAccYear_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void GrdPreDeliveryIns_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdPreDeliveryIns);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdRework_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdRework);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdJobcard_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdJobcard);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdRej_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdRej);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtRwInspNo_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtRwInspNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtRwPartNo_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtRwPartNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtRwInspDt_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtRwInspDt_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtRwPartName_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtRwPartName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtReQty_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtReQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void txtInspI_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void txtInspI_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void txtPartNoInn_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void txtPartNoInn_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void txtInspDtI_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void txtInspDtI_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void txtPartNameInn_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void txtPartNameInn_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtJobQty_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtJobQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtRejInspNo_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtRejInspNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtRejPartNo_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtRejPartNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtRejInspDt_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtRejInspDt_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtRejPartName_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtRejPartName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtQty_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtCustname_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtPartname_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtTotqty_KeyDown(object sender, KeyEventArgs e)
        {
           /// e.Handled = true;
        }
        
        private void GrdPreDeliveryIns_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdPreDeliveryIns.RowCount > 1)
                {
                    LblDelRow.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                }
                lblRowIns.Visible = true;
                MinMaxValid();

                if (GrdPreDeliveryIns.RowCount > 0)
                {
                    ArrayvalueValid();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ArrayvalueValid()
        {
            double[] P = new double[5];
            for (int c = 6; c <= 10; c++)
            {
                if (SW.IsNumericNew(GrdPreDeliveryIns.CurrentRow.Cells[c].Value) == true)
                {
                    if (GrdPreDeliveryIns.CurrentRow.Cells[c].Value != "" && GrdPreDeliveryIns.CurrentRow.Cells[c].Value != null)
                        P[c - 6] = Convert.ToDouble(GrdPreDeliveryIns.CurrentRow.Cells[c].Value);
                }
                else
                {
                    P[c - 6] = 0;
                }

            }
            for (int k = 0; k < 5; k++)
            {
                if (P[k] == 0 || P[k] == 0)
                {
                    P[k] = 0;
                    if (P.Max() != 0)
                    {
                        P[k] = P.Max();
                    }
                }
            }
            GrdPreDeliveryIns.CurrentRow.Cells[16].Value = P.Min();
            GrdPreDeliveryIns.CurrentRow.Cells[17].Value = P.Max();
        }
        private void GrdPreDeliveryIns_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdPreDeliveryIns.RowCount > 1)
                {
                    LblDelRow.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                }
                lblRowIns.Visible = false;

                MinMaxValid();

                if (GrdPreDeliveryIns.RowCount > 0)
                {
                    ArrayvalueValid();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdRework_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdRework.CurrentCell.ColumnIndex == 2)
                {
                    Callsearch("Rework");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDeliveryInsp");
                    FrmV.Show(this);
                }
                else if (GrdRework.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("Opcode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDeliveryInsp");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdRework_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdRework.CurrentCell.ColumnIndex == 0)
                {
                    LblHelp2.Visible = true;
                }
                if (GrdRework.RowCount > 1)
                {
                    LblRewDelRow.Visible = true;
                }
                else
                {
                    LblRewDelRow.Visible = false;
                }
                LblRewRowIns.Visible = true;
                if (Convert.ToString(GrdRework.CurrentRow.Cells[0].Value) == "")
                {
                    GrdRework.CurrentRow.Cells[1].ReadOnly = true;
                }
                else
                {
                    GrdRework.CurrentRow.Cells[1].ReadOnly = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdRework_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdRework.RowCount > 1)
                {
                    LblRewDelRow.Visible = true;
                }
                else
                {
                    LblRewDelRow.Visible = false;
                }
                LblRewRowIns.Visible = false;
                LblHelp2.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void Calculation()
        {
            try
            {
                digit();
                Double JobCardQty = 0, AccQty = 0, ConAccQty = 0, RejQty = 0, RwQty = 0, LotSize = 0, TAccQty = 0, TRejQty = 0, TRwQty = 0;
                for (int i = 0; i < GrdJobcard.RowCount - 1; i++)
                {
                    JobCardQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[1].Value);
                    //if (Convert.ToDouble(GrdJobcard.Rows[i].Cells[2].Value) == 0)
                    //GrdJobcard.Rows[i].Cells[2].Value = JobCardQty.ToString("0.0");
                    AccQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[2].Value);
                    ConAccQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[3].Value);

                   //StNo = Convert.ToDouble(GrdJobcard.Rows[i].Cells[8].Value);
                    //if (StNo > 0)
                    //{

                    //    double EndingNo = Convert.ToDouble(FindEndOfSlNo(StNo, AccQty));
                    //    GrdJobcard.Rows[i].Cells[9].Value = EndingNo.ToString();
                    //}

                   
                        
                    if (AccQty > JobCardQty)
                    {
                        MessageBox.Show("Accepted Qty Should Not Be Greater then JobCard Qty", SW.strCompanyName);
                        GrdJobcard.Rows[i].Cells[2].Value = "0.0";
                        GrdJobcard.Rows[i].Cells[4].Value = "0.0";
                        GrdJobcard.Rows[i].Cells[6].Value = "0.0";
                        return;
                    }

                    //if (LotSize < (TAccQty + TRejQty + TRwQty))
                    //{
                    //    MessageBox.Show("Total Quantity is:" + LotSize, SW.strCompanyName);
                    //    GrdJobcard.Rows[i].Cells[2].Value = "0.0";
                    //    GrdJobcard.Rows[i].Cells[4].Value = "0.0";
                    //    GrdJobcard.Rows[i].Cells[5].Value = "0.0";
                    //    return;
                    //}


                    if (Convert.ToDouble(JobCardQty - (AccQty + Convert.ToDouble(GrdJobcard.Rows[i].Cells[4].Value))) > 0)
                    {
                        GrdJobcard.Rows[i].Cells[6].Value = Convert.ToDouble(JobCardQty - (AccQty + Convert.ToDouble(GrdJobcard.Rows[i].Cells[4].Value)));
                    }
                    else
                    {
                        GrdJobcard.Rows[i].Cells[6].Value = "0.0";
                    }

                    if (Convert.ToDouble(JobCardQty - (AccQty + Convert.ToDouble(GrdJobcard.Rows[i].Cells[6].Value))) > 0)
                    {
                        GrdJobcard.Rows[i].Cells[4].Value = Convert.ToDouble(JobCardQty - (AccQty + Convert.ToDouble(GrdJobcard.Rows[i].Cells[6].Value)));
                    }
                    else
                    {
                        GrdJobcard.Rows[i].Cells[4].Value = "0.0";
                    }

                    RejQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[4].Value);
                    RwQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[6].Value);
                    LotSize = Convert.ToDouble(txtLotQty.Text);
                    TAccQty = TAccQty + AccQty;
                    TRejQty = TRejQty + RejQty;
                    TRwQty = TRwQty + RwQty;

                }

                TxtRejQty.Text = TRejQty.ToString();
                TxtReworkqty.Text = TRwQty.ToString();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }



        private void GrdJobcard_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdJobcard.CurrentCell.ColumnIndex == 0)
                {
                    LblHelp3.Visible = true;
                }
                if (GrdJobcard.RowCount > 1)
                {
                    LblJobDelRow.Visible = true;
                }
                else
                {
                    LblJobDelRow.Visible = false;
                }
                LblJobInsRow.Visible = true;

                //ChckJobStkQty();
                Calculation();
               // CalculateLotNo();

                 

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdJobcard_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (StrAction != "Cancel")
                {

                    if (GrdJobcard.RowCount > 1)
                    {
                        LblJobDelRow.Visible = true;
                    }
                    else
                    {
                        LblJobDelRow.Visible = false;
                    }
                    LblJobInsRow.Visible = false;
                    LblHelp3.Visible = false;
                    //ChckJobStkQty();
                    Calculation();
                   // CalculateLotNo();
                    if (GrdJobcard.CurrentCell.ColumnIndex == 2)
                    {
                        TotalAccQty();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void TotalAccQty()
        {
            Double _Qty, _Rate, _Amount, _GridAmount, _TotAmt;
            _TotAmt = 0;

            for (int i = 0; i < GrdJobcard.RowCount - 1; i++)
            {
                _Qty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[2].Value);
                _TotAmt = _TotAmt + _Qty;
                TxtTotalqty.Text = _TotAmt.ToString();

            }
        }
        private void GrdJobcard_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdJobcard.CurrentCell.ColumnIndex == 0)
                {
                    if (ChkSemiFinished.Checked == false)
                    {
                        Callsearch("JobCard");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDeliveryInsp");
                        FrmV.Show(this);
                    }
                    else
                    {
                        Callsearch("SemiJobCard");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDeliveryInsp");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdRej_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdRej.CurrentCell.ColumnIndex == 0)
                {
                    LblHelp4.Visible = true;
                }
                if (GrdRej.RowCount > 1)
                {
                    LblRejDelRow.Visible = true;
                }
                else
                {
                    LblRejDelRow.Visible = false;
                }
                LblRejInsRow.Visible = true;

                if (Convert.ToString(GrdRej.CurrentRow.Cells[0].Value) == "")
                {
                    GrdRej.CurrentRow.Cells[2].ReadOnly = true;
                }
                else
                {
                    GrdRej.CurrentRow.Cells[2].ReadOnly = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdRej_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdRej.RowCount > 1)
                {
                    LblRejDelRow.Visible = true;
                }
                else
                {
                    LblRejDelRow.Visible = false;
                }
                LblRejInsRow.Visible = false;
                LblHelp4.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdRej_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdRej.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("Reject");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDeliveryInsp");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void ChckJobStkQty()
        {
            try
            {

                String JobCardNo;
                Double StkQty = 0, Qty = 0, OldQty = 0, RejQty = 0, RwQty = 0, AccQty = 0, LotQty = 0;
                StkQty = 0; Qty = 0; OldQty = 0;
                for (int i = 0; i < GrdJobcard.RowCount - 1; i++)
                {
                    digit();

                    JobCardNo = Convert.ToString(GrdJobcard.Rows[i].Cells[0].Value);
                    LotQty = Convert.ToDouble(txtLotQty.Text);
                    Qty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[1].Value);
                    AccQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[2].Value);
                   
                    RejQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[4].Value);
                    RwQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[6].Value);
                    String LotNo = Convert.ToString(GrdJobcard.Rows[i].Cells[9].Value);


                    DataTable DtStk = new DataTable();
                    DataTable DtStkOld = new DataTable();
                    DtStk = BL.PreDeliveryInspSelect("PartStock", JobCardNo.ToString(), "", TxtLocationCode.Text, TxtPartcode.Text, 0, LotNo, "", "", "", "", "");
                    DtStkOld = BL.PreDeliveryInspSelect("OldStock", TxtLocationCode.Text + "" + TxtInsNo.Text + "/" + TxtAccYear.Text, "", TxtLocationCode.Text, JobCardNo, 0, LotNo, "", "", "", "", "");

                    int rows = DtStk.Rows.Count;
                    int rows2 = DtStkOld.Rows.Count;

                    if (rows > 0)
                    {
                        if (DtStk.Rows[0]["Quantity"] == DBNull.Value)
                        {
                            StkQty = 0;
                        }
                        else
                        {
                            StkQty = Convert.ToDouble(DtStk.Rows[0]["Quantity"].ToString());
                        }

                        if (DtStkOld.Rows.Count > 0)
                        {
                            if (DtStkOld.Rows[0]["JobCardQty"] == DBNull.Value)
                            {
                                OldQty = 0;
                            }
                            else
                            {
                                OldQty = Convert.ToDouble(DtStkOld.Rows[0]["JobCardQty"].ToString());
                            }
                        }
                    }


                    if (Qty > (StkQty + OldQty))
                    {
                        MessageBox.Show("Available Stock Quantity in Row No:" + (i + 1) + " is::" + (StkQty + OldQty), SW.strCompanyName);
                        GrdJobcard.Rows[i].Cells[1].Value = 0.00;
                        GrdJobcard.Rows[i].Cells[2].Value = 0.00;
                        GrdJobcard.Rows[i].Cells[3].Value = 0.00;
                        return;
                    }
                        
                    
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

      

        private void TxtRejQty_KeyDown(object sender, KeyEventArgs e)
        {
            //e.Handled = true;
        }

        private void TxtReworkqty_KeyDown(object sender, KeyEventArgs e)
        {
            //e.Handled = true;
        }

        private void FrmFinalInsp_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
                SW.SetFunctionalrights("Quality", "Pre Dispatch Inspection");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Tolerancevalue()
        {
            //double a = 0.00, b = 0.00, c = 0.00, d = 0.00, f = 0.00;
            //for (int i = 0; i < GrdPreDeliveryIns.RowCount - 1; i++)
            //{
            //    for (int k = 6; k < 15; i++)
            //    {

            //        a = Convert.ToDouble(GrdPreDeliveryIns.Rows[i].Cells[6].Value);
            //        b = Convert.ToDouble(GrdPreDeliveryIns.Rows[i].Cells[7].Value);
            //        c = Convert.ToDouble(GrdPreDeliveryIns.Rows[i].Cells[8].Value);
            //        d = Convert.ToDouble(GrdPreDeliveryIns.Rows[i].Cells[9].Value);
            //        f = Convert.ToDouble(GrdPreDeliveryIns.Rows[i].Cells[10].Value);                 

            //    }
            //    if (a < b && b < c && c < d && d < f && b<c&& b<d&&)
            //    {

            //    }
           
            //}

        }
       
        private void MinMaxValid()
        {
            try
            {
                Double TolMin = 0.00, TolMax = 0.00, Min = 0.00, Max = 0.00;
                for (int i = 0; i < GrdPreDeliveryIns.RowCount - 1; i++)
                {
                    bool No;
                    for (int j = 6; j < 15; j++)
                    {
                        No = IsDouble(Convert.ToString(GrdPreDeliveryIns.Rows[i].Cells[j].Value));
                        TolMin = Convert.ToDouble(GrdPreDeliveryIns.Rows[i].Cells[2].Value);
                        TolMax = Convert.ToDouble(GrdPreDeliveryIns.Rows[i].Cells[3].Value);
                        Min = TolMin;
                        Max = TolMax;
                        if (No == true)
                        {
                            if (Min > Convert.ToDouble(GrdPreDeliveryIns.Rows[i].Cells[j].Value))
                            {
                                GrdPreDeliveryIns.Rows[i].Cells[j].Style.BackColor = Color.Red;
                            }
                            else if (Max < Convert.ToDouble(GrdPreDeliveryIns.Rows[i].Cells[j].Value))
                            {
                                GrdPreDeliveryIns.Rows[i].Cells[j].Style.BackColor = Color.Red;
                            }
                            else
                            {
                                GrdPreDeliveryIns.Rows[i].Cells[j].Style.ForeColor = Color.Black;
                                GrdPreDeliveryIns.Rows[i].Cells[j].Style.BackColor = Color.White;
                            }
                        }
                        else
                        {
                            GrdPreDeliveryIns.Rows[i].Cells[j].Style.ForeColor = Color.Black;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private bool IsDouble(String value)
        {
            Double number1;
            return Double.TryParse(value, out number1);
        }

       
       
        private void TxtDcdt_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {

                CboDisAssemble.Tag = Convert.ToDouble(TxtRejQty.Text) > 0 ? "S DisAssemble " : "";
                if (BtnSubmit.Text == "&Submit")
                {
                    if (SW.ChkRepeatData("Tbl_PreDeliveryInspHd", "InspNo", TxtLocationCode.Text + TxtInsNo.Text + "/" + TxtAccYear.Text))
                    {
                        StrAction = "Save";
                    }
                }
                else
                {

                    if (SW.ChkReverseData("This Final Inspection No", "Tbl_RetStoreDt", "InspNo", Convert.ToString(GrdRecp1.CurrentRow.Cells["InspNo"].Value), "", "", "Return To Store") == false)
                    {
                        return;
                    }

                    if (SW.ChkReverseData("This Final Inspection No", "Tbl_FinalStockTrans", "FirNo", Convert.ToString(GrdRecp1.CurrentRow.Cells["InspNo"].Value), "TransFlag", "Out", "Invoice") == false)
                    {
                        return;
                    }

                    StrAction = "Update";

                    SW.SetFunctionalrights("Quality", "Pre Dispatch Inspection");
                    if (MdlAuto.StrUpate == "0")
                    {
                        MessageBox.Show("Update not allowed", CompanyName);
                        return;
                    }

                  

                }
                if (SW.ValidateForm(this))
                {
                    if (SW.SWGridValidate(GrdPreDeliveryIns))
                    {

                        //if (ChkSlChecking() == false)
                        //{
                        //    StrAction = "Save";
                        //    return;
                        //}


                        //if (ChkInnerJobCard(DtData3, "JobCard Qty", Convert.ToDouble(txtLotQty.Text)) == false)
                        //{
                        //    return;
                        //}

                        if (ChkInnerJobCard1(DtData3, "JobCard Qty", Convert.ToDouble(TxtAccqty.Text)) == false)
                        {
                            return;
                        }


                        //if (ChkInnerGridQtyChk(DtData2, "Rework", Convert.ToDouble(TxtReworkqty.Text)) == false)
                        //{
                        //    return;
                        //}
                        //if (ChkInnerGridQtyChk(DtData1, "Reject", Convert.ToDouble(TxtRejQty.Text)) == false)
                        //{
                        //    return;
                        //}

                        //if (ChkStockQtyCheck() == false)
                        //{
                        //    return;
                        //}
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);                            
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

        private void FillGrid()
        {

            //GrdRecp1.Rows.Clear();
            DataTable DtFill = new DataTable();
            DtFill = BL.PreDeliveryInspSelect("FillGrid", "", MdlAuto.StrAccYear, "", "", 0, "", "", "", "", CurrentPageIndex.ToString(), CmbPageSize.Text);

            if (DtFill.Rows.Count > 0)
            {
                GrdRecp1.DataSource = DtFill;
            }
            else
            {
                GrdRecp1.DataSource = DtFill;
                GrdRecp1.Refresh();
            }
            //int row = DtFill.Rows.Count;
            //GrdRecp1.Rows.Clear();
            //for (int i = 0; i < row; i++)
            //{
            //    GrdRecp1.Rows.Add();
            //    GrdRecp1.Rows[i].Cells[0].Value = DtFill.Rows[i]["InspNo"].ToString();
            //    GrdRecp1.Rows[i].Cells[1].Value = Convert.ToDateTime(DtFill.Rows[i]["InspDt"]).ToString("dd/MM/yyyy");
            //    GrdRecp1.Rows[i].Cells[2].Value = DtFill.Rows[i]["PartNo"].ToString();
            //    GrdRecp1.Rows[i].Cells[3].Value = DtFill.Rows[i]["PartName"].ToString();

            //}
        }

        private void FillGrid1()
        {
            //GrdRecp1.Rows.Clear();
            DataTable DtFill = new DataTable();
            DtFill = BL.PreDeliveryInspSelect("FillGrid2", "", MdlAuto.StrAccYear, "", "", 0, "", "", "", "", "", "");

            if (DtFill.Rows.Count > 0)
            {
                GrdRecp1.DataSource = DtFill;
            }
            else
            {
                GrdRecp1.DataSource = DtFill;
                GrdRecp1.Refresh();
            }


            //int row = DtFill.Rows.Count;
            //GrdRecp1.Rows.Clear();
            //for (int i = 0; i < row; i++)
            //{
            //    GrdRecp1.Rows.Add();
            //    GrdRecp1.Rows[i].Cells[0].Value = DtFill.Rows[i]["InspNo"].ToString();
            //    GrdRecp1.Rows[i].Cells[1].Value = Convert.ToDateTime(DtFill.Rows[i]["InspDt"]).ToString("dd/MM/yyyy");
            //    GrdRecp1.Rows[i].Cells[2].Value = DtFill.Rows[i]["PartNo"].ToString();
            //    GrdRecp1.Rows[i].Cells[3].Value = DtFill.Rows[i]["PartName"].ToString();

            //}
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {                   
                    StrAction = "Cancel";
                    SW.SetFunctionalrights("Quality", "Pre Dispatch Inspection");
                    SW.SWFormButtonStatus(this, StrAction);
                    DtData1.Rows.Clear();
                    DtData2.Rows.Clear();
                    DtData3.Rows.Clear();
                    DtData5.Rows.Clear();
                    DtData6.Rows.Clear();
                    DtAllocate5.Rows.Clear();
                    PnlInspParameters.Visible = false;
                    groupBox3.Visible = true;
                    GrdPreDeliveryIns.Rows.Clear();
                    GrdRej.Rows.Clear();
                    GrdRework.Rows.Clear();
                    GrdJobcard.Rows.Clear();
                    SW.SWCntrlsClear(this);

                    if (TxtLocationCode.Text == "")
                    {
                        SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    }

                    GrdPreDeliveryIns.Rows.Clear();
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    DataSet DS = new DataSet();
                    DS = BL.Qualitysettingscreen("SelectDynamicPara", "");
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        if (Convert.ToString(DS.Tables[0].Rows[0]["DynamicPara"]) == "1")
                        {

                            groupBox3.Visible = false;
                            PnlInspParameters.Visible = true;
                            //BtnRpt.Visible = true;
                            PnlInspParameters.BringToFront();
                        }
                        else
                        {
                            PnlInspParameters.Visible = false;
                            //BtnRpt.Visible = false;
                        }
                    }
                    else
                    {
                        PnlInspParameters.Visible = false;
                        groupBox3.Visible = true;
                        //  BtnRpt.Visible = false;
                    }
                 ////   Dtp1.Value = DateTime.Now;                    
                    FillGrid();
                    TxtLocationCode.Focus();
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

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtInsp1.Clear();
                FillGrid1();
                TxtInsp1.Focus();
                TxtProCode.Clear();
                TxtProName.Clear();
                TxtProName.ForeColor = Color.Gray;
                TxtProName.Text = "Press F1 For Help";
                this.TxtProName.Leave += new System.EventHandler(this.TxtProName_Leave);
                this.TxtProName.Enter += new System.EventHandler(this.TxtProName_Enter);

                TxtInsp1.ForeColor = Color.Gray;
                TxtInsp1.Text = "Press F1 For Help";
                this.TxtInsp1.Leave += new System.EventHandler(this.TxtInsp1_Leave);
                this.TxtInsp1.Enter += new System.EventHandler(this.TxtInsp1_Enter);

                TxtLocName.ForeColor = Color.Gray;
                TxtLocName.Text = "Press F1 For Help";
                this.TxtLocName.Leave += new System.EventHandler(this.TxtLocName_Leave);
                this.TxtLocName.Enter += new System.EventHandler(this.TxtLocName_Enter);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }           
        }
        public void DisplayFinalDynamicPara(String Type, String InspNo)
        {
            try
            {

                DataSet DS = new DataSet();
                DS = BL.Qualitysettingscreen("SelectDynamicPara", "");
                int row1 = DS.Tables[0].Rows.Count;
                if (row1 > 0)
                {
                    if (Convert.ToString(DS.Tables[0].Rows[0]["DynamicPara"]) == "1")
                    {
                        groupBox3.BringToFront();
                        groupBox3.Visible = true;
                        PnlInspParameters.Visible = true;
                        PnlInspParameters.BringToFront();


                        DataTable InspParam = new DataTable();
                        //TxtRecvQty.Text = Convert.ToString(GrdPndGRN.CurrentRow.Cells[8].Value);
                        //Double QQty = 0;

                        DataTable Ins1 = new DataTable();
                        DataTable Ins2 = new DataTable();

                        Ins1 = BL.PreDeliveryInspSelect("Selectparameter", InspNo, "", "", "", 0, "", "", "", "", "", "");
                        Ins2 = BL.PreDeliveryInspSelect("SelectPARAChara", InspNo, "", "", "", 0, "", "", "", "", "", "");
                        InspParam = BL.PreDeliveryInspSelect("SelectPARA", InspNo, "", "", "", 0, "", "", "", "", "", "");

                        flexparameters.Rows.Count = 2;
                        flexparameters.Rows.Fixed = 2;
                        flexparameters.Cols.Count = 0;
                        flexparameters.Cols.Count += 1;
                        flexparameters[0, flexparameters.Cols.Count - 1] = "Sl No";
                        flexparameters.Cols.Count += 1;
                        flexparameters[0, flexparameters.Cols.Count - 1] = "Parameters";
                        if (Ins2.Rows.Count > 0)
                        {
                            for (int i = 0; i < Ins2.Rows.Count; i++)
                            {
                                flexparameters.Cols.Count += 1;
                                if (Ins2.Rows[i]["Character"].ToString() != "Parameters")
                                {

                                    flexparameters[0, flexparameters.Cols.Count - 1] = Ins2.Rows[i]["Character"].ToString();
                                    flexparameters[1, flexparameters.Cols.Count - 1] = Ins2.Rows[i]["Range"].ToString();
                                }
                                //flexparameters[flexparameters.Rows.Count - 1, 1] = InspParam.Rows[i]["Parameters"].ToString();
                                // flexparameters[1, flexparameters.Cols.Count - 1] = InspParam.Rows[i]["Range"].ToString();
                            }
                        }
                        for (int i = 0; i < Ins1.Rows.Count; i++)
                        {
                            flexparameters.Rows.Count += 1;
                            if (InspParam.Rows[i]["Parameter"].ToString() != "")
                            {
                                flexparameters[flexparameters.Rows.Count - 1, 1] = Ins1.Rows[i]["Parameter"].ToString();

                                for (int j = 2; j < flexparameters.Cols.Count; j++)
                                {
                                    var Results = from row in InspParam.AsEnumerable()
                                                  where
                                                      ((row.Field<String>("Parameter") == Convert.ToString(Ins1.Rows[i]["Parameter"]))
                                                      && (row.Field<string>("Character") == Convert.ToString(flexparameters[0, j])))
                                                  select row;
                                    DataTable DTVocuher = new DataTable();
                                    if (Results.Any())
                                    {
                                        DTVocuher = Results.CopyToDataTable();
                                    }
                                    if (DTVocuher.Rows.Count > 0)
                                    {
                                        flexparameters[flexparameters.Rows.Count - 1, j] = Convert.ToString(DTVocuher.Rows[0]["Value"]);
                                    }
                                }
                            }

                        }
                        //for (int i = 0; i < flexparameters.Rows.Count; i++)
                        //{
                        //    for (int j = 2; j < flexparameters.Cols.Count; j++)
                        //    {
                        //        var Results = from row in InspParam.AsEnumerable()
                        //                      where
                        //                          ((row.Field<String>("Parameter") == Convert.ToString(flexparameters[i, 1])) 
                        //                          && (row.Field<string>("Character") == Convert.ToString(flexparameters[i, j])))
                        //                      select row;
                        //        DataTable DTVocuher = new DataTable();
                        //        if (Results.Any())
                        //        {
                        //            DTVocuher = Results.CopyToDataTable();
                        //        }
                        //        if (DTVocuher.Rows.Count > 0)
                        //        {
                        //            flexparameters[i, j] = Convert.ToString(DTVocuher.Rows[0]["Value"]);
                        //        }
                        //    }

                        //}


                        SW.SWRowHeaderNocomp(flexparameters);

                    }
                    else
                    {
                        PnlInspParameters.Visible = false;
                        groupBox3.Visible = true;

                    }


                }
                else
                {
                    PnlInspParameters.Visible = false;
                    groupBox3.Visible = true;

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        

        private void GrdRecp1_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdRecp1.CurrentRow.Cells["InspNo"].Value) != "" || Convert.ToString(GrdRecp1.CurrentRow.Cells["InspNo"].Value) != null)
                {
                    if (GrdRecp1.CurrentCell.ColumnIndex == 0)
                    {
                        SW.SetFunctionalrights("Quality", "Pre Dispatch Inspection");
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        string sp = Convert.ToString(GrdRecp1.CurrentRow.Cells["InspNo"].Value);
                        string[] sps;
                        TxtLocationCode.Text = TxtInsdt.Text = SW.SWGet_Name("LocationCode", "Tbl_PreDeliveryInspHd", "InspNo", sp);
                        sps = sp.Split("/".ToCharArray());
                        TxtInsNo.Text = sps[0].ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length));
                        TxtAccYear.Text = sps[1];
                        TxtInsdt.Text = SW.SWGet_Name("InspDt", "Tbl_PreDeliveryInspHd", "InspNo", sp);
                        DisplayHeaderTable(sp, "SelectHd");
                        DisplayDtTable(sp, "SelectDt");
                        DisplayJobcardTable("SelectJob", sp);
                        DisplayRejectTable("SelectRej", sp);
                        DisplayRwTable("SelectRew", sp);
                        DisplaySlNo("SlNo", sp);
                        DisplayMGrnno("SelectMGrnno", sp);
                        DisplayFinalDynamicPara("SelectPARA", sp);
                        tbFin.SelectedTab = Add;
                        TxtInsNo.Focus();
                        //DataSet DS = new DataSet();
                        //DS = BL.Qualitysettingscreen("SelectDynamicPara", "");
                        //int row = DS.Tables[0].Rows.Count;
                        //if (row > 0)
                        //{
                        //    if (Convert.ToString(DS.Tables[0].Rows[0]["DynamicPara"]) == "1")
                        //    {
                        //        BtnRpt.Visible = true;
                        //        BtnRpt.Enabled = true;

                        //    }
                        //    else
                        //    {

                        //        BtnRpt.Visible = false;
                        //        BtnRpt.Enabled = false;
                        //    }
                        //}
                        //else
                        //{

                        //    BtnRpt.Visible = false;
                        //    BtnRpt.Enabled = false;
                        //}
                    }
                    else if (GrdRecp1.CurrentCell.ColumnIndex == 1)
                    {
                        SW.SetFunctionalrights("Quality", "Pre Dispatch Inspection");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete Not Allowed", SW.strCompanyName);
                            return;
                        }
                        StrAction = "Delete";
                        TxtInsNo.Text = Convert.ToString(GrdRecp1.CurrentRow.Cells["InspNo"].Value);

                        if (SW.ChkReverseData("This Final Inspection No", "Tbl_RetStoreDt", "InspNo", Convert.ToString(GrdRecp1.CurrentRow.Cells["InspNo"].Value), "", "", "Return To Store"))
                        {
                            if (SW.ChkReverseData("This Final Inspection No", "Tbl_FinalStockTrans", "FirNo", Convert.ToString(GrdRecp1.CurrentRow.Cells["InspNo"].Value), "TransFlag", "Out", "Final Inspection"))
                            {
                                if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    string sp = Convert.ToString(GrdRecp1.CurrentRow.Cells["InspNo"].Value);
                                    string[] sps;
                                    sps = sp.Split("/".ToCharArray());
                                    TxtInsNo.Text = sps[0];
                                    TxtAccYear.Text = sps[1];

                                    BL.PreDeliveryInspSelect("Delete", sp, "", "", "", 0, "", "", "", "", "", "");

                                    DtData1.Rows.Clear();
                                    DtData2.Rows.Clear();
                                    DtData3.Rows.Clear();
                                    DtData5.Rows.Clear();
                                    DtAllocate5.Rows.Clear();

                                    GrdPreDeliveryIns.Rows.Clear();
                                    GrdRej.Rows.Clear();
                                    GrdRework.Rows.Clear();
                                    GrdJobcard.Rows.Clear();
                                    TxtInsp1.Clear();
                                    SW.SWCntrlsClear(this);
                                    if (TxtLocationCode.Text == "")
                                    {
                                        SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                                    }
                                    FillGrid();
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

        private void TxtInsp1_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Insp");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDeliveryInsp");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInsp1_Enter(object sender, EventArgs e)
        {
            try
            {
                if (TxtInsp1.Text == "Press F1 For Help")
                {
                    TxtInsp1.Text = "";
                    TxtInsp1.ForeColor = Color.Black;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInsp1_Leave(object sender, EventArgs e)
        {
            try
            {
                if (TxtInsp1.Text.Length == 0)
                {
                    TxtInsp1.Text = "Press F1 For Help";
                    TxtInsp1.ForeColor = Color.LightGray;

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInsp1_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Insp");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDeliveryInsp");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
                e.Handled = true;
                TxtInsp1.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInsp1_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Insp");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDeliveryInsp");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                TxtInsp1.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmFinalInsp_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsSales", "Parent", "PreDeliveryInspection", "MenuName", "Update", "Count", "2", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsSales", "Parent", "PreDeliveryInspection", "MenuName", "Delete", "Count", "2", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp1 == "")
                {
                    MdlAuto.StrDelete = "0";
                }
                else
                {
                    MdlAuto.StrDelete = "1";
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

      

        private void GrdRecp1_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdRecp1);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

         

        private void BtnOkRW_Click(object sender, EventArgs e)
        {
            try
            {
                if (SW.SWGridValidate(GrdRework))
                {
                    InnerDataDelRw(DtData2);
                    Double count = 0.0, a = 0.0;
                    Double VntQty;
                    VntQty = Convert.ToDouble(TxtReQty.Text);
                    for (int i = 0; i < GrdRework.Rows.Count - 1; i++)
                    {
                        count = Convert.ToDouble(GrdRework.Rows[i].Cells[4].Value);
                        a = a + count;
                    }
                    for (int i = 0; i < GrdRework.RowCount - 1; i++)
                    {
                        if (Convert.ToString(GrdRework.Rows[i].Cells[0].Value) == "" || Convert.ToString(GrdRework.Rows[i].Cells[0].Value) == null)
                        {
                            MessageBox.Show("Reason Code should not be empty", SW.strCompanyName);
                            GrdRework.Rows[i].Cells[4].Value = 0.00;
                            GrdRework.Rows.Clear();
                            LblDelRow.Visible = false;
                            goto Skip;
                        }
                        else if (Convert.ToString(GrdRework.Rows[i].Cells[5].Value) == "" || Convert.ToString(GrdRework.Rows[i].Cells[5].Value) == null)
                        {
                            MessageBox.Show("To be produce should not be empty", SW.strCompanyName);
                            return;
                        }
                        else
                        {
                            if (Convert.ToDouble(VntQty) != a)
                            {
                                MessageBox.Show("Total Quantity mismatch with Rework Quantity:" + VntQty);
                                return;
                            }
                        }
                    }
                    for (int i = 0; i < GrdRework.RowCount - 1; i++)
                    {
                        string com = TxtLocationCode.Text + TxtInsNo.Text + "/" + TxtAccYear.Text;
                        DRow2 = DtData2.NewRow();
                        DRow2["InspNo"] = Convert.ToString(com);
                        DRow2["OPCode"] = Convert.ToString(GrdRework.Rows[i].Cells[0].Value);
                        DRow2["OPName"] = Convert.ToString(GrdRework.Rows[i].Cells[1].Value);
                        DRow2["ReasonCode"] = Convert.ToString(GrdRework.Rows[i].Cells[2].Value);
                        DRow2["ReasonName"] = Convert.ToString(GrdRework.Rows[i].Cells[3].Value);
                        DRow2["Qty"] = Convert.ToString(GrdRework.Rows[i].Cells[4].Value);
                        DRow2["TobeProduceTo"] = Convert.ToString(GrdRework.Rows[i].Cells[5].Value);
                        DRow2["SINO"] = Convert.ToInt32(i + 1);
                        DRow2["AssPartNo"] = Convert.ToString(txtAssPartNo.Text);
                        DRow2["Jobcardno"] = Convert.ToString(TxtRWjobcard.Text);
                        DtData2.Rows.Add(DRow2);
                        DtAllocate2 = DtData2;

                    }
                   
                    GrpJob.Visible = true;
                Skip:
                    return;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnCancelRw_Click(object sender, EventArgs e)
        {
            try
            {
                ControlVisible();               
                GrpRewrk.Visible = false;
                GrdRework.Rows.Clear();                             
                lblhelp.Visible = false;
                lblDt.Visible = false;
                LblDelRow.Visible = false;
                GrpJob.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void btnOkJob_Click(object sender, EventArgs e)
        {
            try
            {
                LblDelRow.Visible = false;
                InnerDataDelJob(DtData3);
                Double count = 0.0, a = 0.0, VntQty;
                Double JobCardQty=0, AccQty = 0.0, RejQty = 0.0, RwQty = 0.0, LotSize = 0.0, TAccQty = 0.0, TRejQty = 0.0, TRwQty = 0.0,CondAccQty=0 ;
                string ItemTyp = "";

                ItemTyp = SW.SWGet_Name("SerialNoApplicable", "Tbl_ItemHd", "ItemCode", TxtPartcode.Text);

                if (ItemTyp.ToString() == "Yes")
                {

                    if (ChkInnerQty() == false)
                    {
                        return;
                    }

                    GrdJobcard.Tag = "SNOOOOOOOOOOO";
                }
                else
                {
                    GrdJobcard.Tag = "SNOOOOOOOOOOO";
                }

                if (SW.SWGridValidate(GrdJobcard)==false)
                {
                    return;
                }


                LotSize = Convert.ToDouble(txtLotQty.Text);
                VntQty = Convert.ToDouble(TxtAccqty.Text);
                DtData6.Clear();
                DataTable DT = new DataTable();
                for (int i = 0; i < GrdJobcard.Rows.Count - 1; i++)
                {
                    count = Convert.ToDouble(GrdJobcard.Rows[i].Cells[1].Value);
                    a = a + count;

                    JobCardQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[1].Value);
                    AccQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[2].Value);
                    CondAccQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[3].Value);
                    RejQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[4].Value);
                    RwQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[6].Value);
                    string JOBNo = Convert.ToString(GrdJobcard.Rows[i].Cells[0].Value);
                    DT = BL.MGRNselectPreDeliveryInsp(JOBNo, TxtPartcode.Text, JobCardQty, TxtLocationCode.Text, TxtLocationCode.Text + TxtInsNo.Text + "/" + TxtAccYear.Text);


                    foreach (DataRow dr in DT.Rows)
                    {
                        // if (/* some condition */)
                        DtData6.Rows.Add(dr.ItemArray);

                    }
                    
                    TAccQty = TAccQty + AccQty;
                    TRejQty = TRejQty + RejQty;
                    TRwQty = TRwQty + RwQty;

                }
                int row = DtData6.Rows.Count;

                if (row > 0)
                {
                    TxtMGrnno.Text = "";
                    TxtMItemCode.Text = "";
                    GrdMGrnno.Rows.Fixed = 1;
                    GrdMGrnno.DataSource = DtData6;
                    SW.SWRowHeaderNoComp(GrdMGrnno);
                    for (int i = 0; i < row + 1 - 1; i++)
                    {
                        if (TxtMGrnno.Text == DtData6.Rows[i]["GrnNo"].ToString())
                        {

                            TxtMGrnno.Text = DtData6.Rows[i]["GrnNo"].ToString();
                            TxtMItemCode.Text = DtData6.Rows[i]["Mitemcode"].ToString();
                        }
                        else
                        {
                            TxtMGrnno.Text = TxtMGrnno.Text.ToString() + DtData6.Rows[i]["GrnNo"].ToString();
                            TxtMItemCode.Text = TxtMItemCode.Text.ToString() + DtData6.Rows[i]["Mitemcode"].ToString();
                        }

                    }
                }

                #region Range Based Serial No Checking
                //for (int i = 0; i < GrdJobcard.RowCount - 1; i++)
                        //{
                        //    DataSet DS = new DataSet();
                        //    string GroupCode = SW.SWGet_Name("SubGroup", "Tbl_ItemHd", "ItemCode", TxtPartcode.Text);
                        //    int SlCount = 0;

                        //    for (i = 0; i < GrdJobcard.RowCount - 1; i++)
                        //    {

                        //      DS = BL.InvoiceDatas("ChkSlNoIn", TxtLocationCode.Text, "", TxtPartcode.Text, Convert.ToString(GrdJobcard.Rows[i].Cells[7].Value), Convert.ToDouble(GrdJobcard.Rows[i].Cells[8].Value), Convert.ToDouble(GrdJobcard.Rows[i].Cells[9].Value), GroupCode, "", Convert.ToString(GrdJobcard.Rows[i].Cells[6].Value));
                        //        int row = DS.Tables[0].Rows.Count;
                        //        if (row > 0)
                        //        {
                        //            if (DS.Tables[0].Rows[0]["SlCount"] != DBNull.Value)
                        //            {
                        //                SlCount = Convert.ToInt16(DS.Tables[0].Rows[0]["SlCount"]);
                        //            }
                        //        }


                        //        if (SlCount > 0)
                        //        {
                        //            MessageBox.Show("Already Inwarded This Row No --> " + Convert.ToInt16(i + 1) + " ", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        //            return;

                        //        }
                        //    }

                //}

                #endregion


                TxtAccqty.Text = TAccQty.ToString();
                
                TxtRejQty.Text = TRejQty.ToString();
                
                TxtReworkqty.Text = TRwQty.ToString();

                if (LotSize != a)
                {
                    MessageBox.Show("Total Quantity is:" + LotSize, SW.strCompanyName);
                    goto Skip;
                }
                DtData3.Rows.Clear();
                for (int i = 0; i < GrdJobcard.RowCount - 1; i++)
                {
                    string com = TxtLocationCode.Text + TxtInsNo.Text + "/" + TxtAccYear.Text;
                    DRow3 = DtData3.NewRow();
                    DRow3["InspNo"] = Convert.ToString(com);
                    DRow3["JobCardNo"] = Convert.ToString(GrdJobcard.Rows[i].Cells[0].Value);
                    DRow3["JobCardQty"] = Convert.ToString(GrdJobcard.Rows[i].Cells[1].Value);
                    DRow3["AcceptedQty"] = Convert.ToDouble(GrdJobcard.Rows[i].Cells[2].Value);
                    DRow3["MfgLocation"] = Convert.ToString(GrdJobcard.Rows[i].Cells[8].Value);
                    DRow3["BatchNo"] = Convert.ToString(GrdJobcard.Rows[i].Cells[9].Value);
                    DRow3["StartNo"] = Convert.ToDouble(GrdJobcard.Rows[i].Cells[10].Value);
                    DRow3["EndNo"] = Convert.ToDouble(GrdJobcard.Rows[i].Cells[11].Value);
                    DRow3["SINO"] = Convert.ToInt32(i + 1);
                    DRow3["RejQty"] = Convert.ToDouble(GrdJobcard.Rows[i].Cells[4].Value);
                    DRow3["RwQty"] = Convert.ToDouble(GrdJobcard.Rows[i].Cells[6].Value);
                 
                    DtData3.Rows.Add(DRow3);
                    DtAllocate3 = DtData3;

                }
                if (ChkInnerJobCard1(DtData3, "JobCard Qty", Convert.ToDouble(TxtAccqty.Text)) == false)
                {
                    return;
                }


                if (ChkInnerGridQtyChk(DtData2, "Rework", Convert.ToDouble(TxtReworkqty.Text)) == false)
                {
                    return;
                }
                if (ChkInnerGridQtyChk(DtData1, "Reject", Convert.ToDouble(TxtRejQty.Text)) == false)
                {
                    return;
                }

              //  DtData5 = BL.FinalSerialNoSelect(Convert.ToString(TxtLocationCode.Text + TxtInsNo.Text + "/" + TxtAccYear.Text), DtAllocate3, "SlNo");


                GrdPreDeliveryIns.Visible = true;
                GrpJob.Visible = false;
                ControlVisible();
                Dtp1.Visible = true;

                GrpJob.SendToBack();
                PnlInspParameters.Visible = true;
              
              //  BtnRej.Visible = true;
               // BtnRework.Visible = true;
                BtnJobcard.Visible = true;
                groupBox1.Visible = true;
                groupBox2.Visible = true;
                groupBox3.Visible = true;
                lblhelp.Visible = false;
                lblDt.Visible = false;
                LblDelRow.Visible = false;

            Skip:
                return;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }



        private bool ChkInnerQty()
        {

            bool ChkQty = true;

            DataTable DTMain = new DataTable();
            DataRow DRow1;

            DTMain.Columns.Add(new DataColumn("InspNo", typeof(string)));
            DTMain.Columns.Add(new DataColumn("JobCardNo", typeof(string)));
            DTMain.Columns.Add(new DataColumn("ReturnQty", typeof(double)));


            for (int i = 0; i < GrdJobcard.RowCount - 1; i++)
            {
                DRow1 = DTMain.NewRow();
                DRow1["InspNo"] = TxtLocationCode.Text+""+TxtInsNo.Text+"/"+TxtAccYear.Text;
                DRow1["JobCardNo"] = Convert.ToString(GrdJobcard.Rows[i].Cells[0].Value);
                DRow1["ReturnQty"] = Convert.ToDouble(GrdJobcard.Rows[i].Cells[2].Value);
                DTMain.Rows.Add(DRow1);
            }


            DataSet DS = new DataSet();
            DS = BL.ChkRetStoreInnerQty("", DTMain, DtData5, "InnerChk");

            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                if (Convert.ToString(DS.Tables[0].Rows[0]["Result"]) == "OK")
                {
                    ChkQty = true;
                }
                else
                {
                    MessageBox.Show("" + Convert.ToString(DS.Tables[0].Rows[0]["Result"]) + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    ChkQty = false;
                }
            }
            DTMain.Rows.Clear();
            return ChkQty;
        }


        private void btnCanclJob_Click(object sender, EventArgs e)
        {
            try
            {
                ControlVisible();
                //BtnRework.Visible = true;
                BtnJobcard.Visible = true;
                //BtnRej.Visible = true;
                GrpRej.Visible = false;
                GrdPreDeliveryIns.Visible = true;
                GrpJob.Visible = false;
                GrpRewrk.Visible = false;
                Dtp1.Visible = true;
                GrdJobcard.Rows.Clear();
                groupBox1.Visible = true;
                groupBox2.Visible = true;
                groupBox3.Visible = true;
                lblhelp.Visible = false;
                lblDt.Visible = false;
                LblDelRow.Visible = false;
                txtsJobCardNo.Text = "";
                txtSProductCode.Text = "";
                if (StrAction == "Save")
                {
                    DtData3.Rows.Clear();
                    DtData5.Rows.Clear();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnokRej_Click(object sender, EventArgs e)
        {
            try
            {
                InnerDataDelRej(DtData1);
                Double count = 0.0, a = 0.0;
                Double VntQty;
                VntQty = Convert.ToDouble(TxtQty.Text);
                for (int i = 0; i < GrdRej.Rows.Count - 1; i++)
                {
                    count = Convert.ToDouble(GrdRej.Rows[i].Cells[2].Value);
                    a = a + count;
                }
                for (int i = 0; i < GrdRej.RowCount - 1; i++)
                {
                    if (Convert.ToString(GrdRej.Rows[i].Cells[0].Value) == "" || Convert.ToString(GrdRej.Rows[i].Cells[0].Value) == null)
                    {
                        MessageBox.Show("Reason Code should not be empty", SW.strCompanyName);
                        GrdRej.Rows[i].Cells[2].Value = 0.00;
                        GrdRej.Rows.Clear();
                        LblDelRow.Visible = false;
                        goto Skip;
                    }
                    else if (Convert.ToString(GrdRej.Rows[i].Cells[3].Value) == "" || Convert.ToString(GrdRej.Rows[i].Cells[3].Value) == null)
                    {
                        MessageBox.Show("Type should not be empty", SW.strCompanyName);
                        return;
                    }
                    else
                    {
                        if (Convert.ToDouble(VntQty) != a)
                        {
                            MessageBox.Show("Total Quantity mismatch with Rejected Quantity:" + VntQty);
                            return;
                        }
                    }
                }
                for (int i = 0; i < GrdRej.RowCount - 1; i++)
                {
                    string com = TxtLocationCode.Text + TxtInsNo.Text + "/" + TxtAccYear.Text;
                    DRow1 = DtData1.NewRow();
                    DRow1["InspNo"] = Convert.ToString(com);
                    DRow1["ReasonCode"] = Convert.ToString(GrdRej.Rows[i].Cells[0].Value);
                    DRow1["ReasonName"] = Convert.ToString(GrdRej.Rows[i].Cells[1].Value);
                    DRow1["Qty"] = Convert.ToString(GrdRej.Rows[i].Cells[2].Value);
                    DRow1["Type"] = Convert.ToString(GrdRej.Rows[i].Cells[3].Value);
                    DRow1["SINO"] = Convert.ToInt32(i + 1);
                    DRow1["Jobcardno"] = Convert.ToString(TxtRJjobcard.Text);                    
                    DtData1.Rows.Add(DRow1);
                    DtAllocate1 = DtData1;

                }
                
                GrpRej.Visible = false;
                ControlVisible();                
                lblhelp.Visible = false;
                lblDt.Visible = false;
                LblDelRow.Visible = false;
                GrpJob.Visible = true;
            Skip:
                return;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnCancelrej_Click(object sender, EventArgs e)
        {
            try
            {
                ControlVisible();
                GrpRej.Visible = false;
                lblhelp.Visible = false;
                lblDt.Visible = false;
                LblDelRow.Visible = false;
                GrpJob.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void tbFin_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (tbFin.SelectedTab.Text == "Edit")
                {                   
                    DtData1.Rows.Clear();
                    DtData2.Rows.Clear();
                    DtData3.Rows.Clear();
                    DtData6.Rows.Clear();
                    
                    GrdPreDeliveryIns.Rows.Clear();
                    GrdRej.Rows.Clear();
                    GrdRework.Rows.Clear();
                    GrdJobcard.Rows.Clear();
                    SW.SWCntrlsClear(this);

                    if (TxtLocationCode.Text == "")
                    {
                        SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    }

                    StrAction = "Save";
                 
                    StrAction = "Cancel";
                    SW.SetFunctionalrights("Quality", "Pre Dispatch Inspection");
                    SW.SWFormButtonStatus(this, "Cancel");
                    CodeGen();
                    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);

                    }
                    TxtProName.ForeColor = Color.Gray;
                    TxtProName.Text = "Press F1 For Help";
                    this.TxtProName.Leave += new System.EventHandler(this.TxtProName_Leave);
                    this.TxtProName.Enter += new System.EventHandler(this.TxtProName_Enter);

                    TxtInsp1.ForeColor = Color.Gray;
                    TxtInsp1.Text = "Press F1 For Help";
                    this.TxtInsp1.Leave += new System.EventHandler(this.TxtInsp1_Leave);
                    this.TxtInsp1.Enter += new System.EventHandler(this.TxtInsp1_Enter);

                    TxtLocName.ForeColor = Color.Gray;
                    TxtLocName.Text = "Press F1 For Help";
                    this.TxtLocName.Leave += new System.EventHandler(this.TxtLocName_Leave);
                    this.TxtLocName.Enter += new System.EventHandler(this.TxtLocName_Enter);
                    CmbPageSize.SelectedIndex = 0;
                    this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                    //TxtPageNo.Text = "1";
                    FillGrid();
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";                     
                        DtData1.Rows.Clear();
                        DtData2.Rows.Clear();
                        DtData3.Rows.Clear();
                      
                        GrdPreDeliveryIns.Rows.Clear();
                        GrdRej.Rows.Clear();
                        GrdRework.Rows.Clear();
                        GrdJobcard.Rows.Clear();
                        SW.SWCntrlsClear(this);
                        if (TxtLocationCode.Text == "")
                        {
                            SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                        }
                        FillGrid();
                        CodeGen();
                        TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                        TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                        {
                            TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);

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

        private void TxtInsNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void BtnJobcard_Click(object sender, EventArgs e)
        {
            try
            {
                digit();
                if ((Convert.ToDouble(TxtAccqty.Text)+Convert.ToDouble(TxtReworkqty.Text)+Convert.ToDouble(TxtRejQty.Text)) > 0)
                {
                    txtPartNoInn.Text = TxtPartcode.Text;
                    txtPartNameInn.Text = TxtPartname.Text;
                    txtInspI.Text = TxtInsNo.Text;
                    txtInspDtI.Text = TxtInsdt.Text;
                    TxtJobQty.Text = TxtAccqty.Text;
                    Double _Po;
                    _Po = Convert.ToDouble(txtLotQty.Text);
                    if (_Po == 0)
                    {
                        MessageBox.Show("Inspection Quantity Should not be Zero");
                        GrpJob.Visible = false;
                        TxtAccqty.Text = "";
                    }
                    else
                    {
                        SqlConnection SqlCon;
                        SqlCon = SW.SwotConnection();
                        DataTable DtStk = new DataTable();

                        GrdJobcard.Rows.Clear();
                        if (BtnSubmit.Text == "&Submit")
                        {
                            if (DtData3.Rows.Count >= 1)
                            {
                                FillInnerGrid(DtData3, "DtData3");
                            }
                            else
                            {
                                DtStk = BL.PreDeliveryInspSelect("PartStockNew", TxtLocationCode.Text + "" + TxtInsNo.Text + "/" + TxtAccYear.Text, TxtAccYear.Text, TxtLocationCode.Text,TxtPartcode.Text, Convert.ToDouble(txtLotQty.Text), "", "", "", "", "", "");
                                int row1 = DtStk.Rows.Count;
                                
                                if (row1 > 0)
                                {
                                    for (int i = 0; i < row1; i++)
                                    {
                                        GrdJobcard.Rows.Add();
                                        GrdJobcard.Rows[i].Cells[0].Value = DtStk.Rows[i]["JobCardNo"].ToString();
                                        GrdJobcard.Rows[i].Cells[1].Value = Convert.ToDouble(DtStk.Rows[i]["Qty"]);
                                        GrdJobcard.Rows[i].Cells[2].Value = Convert.ToDouble(DtStk.Rows[i]["Qty"]);
                                        
                                        GrdJobcard.Rows[i].Cells[8].Value = "";
                                        GrdJobcard.Rows[i].Cells[9].Value = DtStk.Rows[i]["BatchNo"].ToString();
                                        GrdJobcard.Rows[i].Cells[10].Value = "0";
                                        GrdJobcard.Rows[i].Cells[11].Value = "0";
                                    }
                                }
                            }
                        }

                        if (BtnSubmit.Text == "&Update")
                        {
                            if (DtData3.Rows.Count >= 1)
                            {
                                FillInnerGridNew(DtData3, "DtData3");
                            }
                        }
                        VisibleStatus();
                        BtnRework.Visible = false;
                        BtnRej.Visible = false;
                        BtnJobcard.Visible = false;
                        GrdPreDeliveryIns.Visible = false;
                        GrpRej.Visible = false;
                        GrpRewrk.Visible = false;
                        PnlSerialNo.Visible = false;
                        GrpJob.Visible = true;
                        GrpJob.BringToFront();
                        PnlInspParameters.Visible = false;
                       
                        //GrpJob.Width = 637;
                        //GrpJob.Height = 380;
                        //GrpJob.Left = (this.Width / 2) - (GrpJob.Width / 2);
                        //GrpJob.Top = (this.Height / 3) - (GrpJob.Height / 3);
                        
                        Dtp1.Visible = false;
                        btnOkJob.Visible = true;
                        btnCanclJob.Visible = true;
                        LblDelRow.Visible = false;
                        groupBox1.Visible = false;
                        groupBox2.Visible = false;
                        groupBox3.Visible = false;
                        lblRowIns.Visible = false;
                        LblDelRow.Visible = false;
                        GrdJobcard.Columns[9].ReadOnly = true;
                        
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString());
            }
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDeliveryInsp");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDeliveryInsp");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDeliveryInsp");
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

        private void txtLotQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                e.Handled = false;
            }
            else
            {
                e.Handled = true;
            }
        }

        private void txtTotQty_KeyPress(object sender, KeyPressEventArgs e)
        {

            e.Handled = true;
        }

        private void TxtAccqty_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void txtLotQty_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    double Tt = 0.00;
                    digit();
                    if (txtLotQty.Text != "")
                    {
                        if (Convert.ToDouble(txtLotQty.Text) > 0)
                        {
                            if (Convert.ToDouble(TxtRejQty.Text) == 0 && Convert.ToDouble(TxtReworkqty.Text) == 0)
                            {
                                TxtAccqty.Text = txtLotQty.Text;
                            }
                            else
                            {

                                Tt = Convert.ToDouble(txtLotQty.Text) + Convert.ToDouble(TxtRejQty.Text) + Convert.ToDouble(TxtReworkqty.Text);


                                //TxtAccqty.Text = Tt.ToString();
                            }
                            BtnJobcard.Enabled = true;

                        }
                        else
                        {
                            TxtAccqty.Text = "0";
                            BtnJobcard.Enabled = false;
                            GrdJobcard.Rows.Clear();
                            DtData3.Rows.Clear();
                        }
                    }
                    else
                    {
                        BtnJobcard.Enabled = false;
                        DtData3.Rows.Clear();
                        GrdJobcard.Rows.Clear();

                    }
                    if (TxtRejQty.Text == "0")
                    {
                        DtData1.Rows.Clear();
                        GrdRej.Rows.Clear();
                    }
                    if (TxtReworkqty.Text == "0")
                    {
                        DtData2.Rows.Clear();
                        GrdRework.Rows.Clear();
                    }
                    if (txtTotQty.Text != "" && txtLotQty.Text != "")
                    {
                        if (Convert.ToDouble(txtTotQty.Text) < Convert.ToDouble(txtLotQty.Text))
                        {
                            MessageBox.Show("Inspected Qty Should Not Gtreater than Produced Qty");
                            txtLotQty.Text = "0.00";
                            return;
                        }
                    }
                }
                else
                {
                    BtnJobcard.Enabled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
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

        private void ChkSlAccQty_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkSlAccQty.Checked == true)
            {
                for (int i = 0; i < GrdSerialNo.Rows.Count - 1; i++)
                {
                    GrdSerialNo.Rows[i].Cells[4].Value = true;
                    
                }
                CellCalc();
            }
            else
            {
                for (int i = 0; i < GrdSerialNo.Rows.Count - 1; i++)
                {
                    GrdSerialNo.Rows[i].Cells[4].Value = false;
                }
                CellCalc();
            }
        }


        private void CellCalc()
        {

            int count = 0;

            for (int k = 0; k < GrdSerialNo.Rows.Count - 1; k++)
            {
                if (Convert.ToBoolean(GrdSerialNo.Rows[k].Cells[4].Value) == true)
                {
                    count = count + 1;
                }
                
                TxtSlAccpQty.Text = count.ToString();
                 
            }
        }

        private void BtnSlOk_Click(object sender, EventArgs e)
        {
            try
            {
                CellCalc();
                Double TotSlQty = 0;
                TotSlQty = Convert.ToDouble(TxtSlAccpQty.Text);
                if (Convert.ToDouble(txtsJobCardQty.Text) == TotSlQty)
                {


                    InnerDataDelMainSl(DtData5, TxtInsNo.Text + "" + TxtLocationCode.Text + "/" + TxtAccYear.Text, txtsJobCardNo.Text);
                    
                    for (int i = 0; i < GrdSerialNo.RowCount - 1; i++)
                    {
                        if (Convert.ToBoolean(GrdSerialNo.Rows[i].Cells[4].Value) == true)  
                        {
                            String com = TxtLocationCode.Text + TxtInsNo.Text + "/" + TxtAccYear.Text;
                            DRowSl = DtData5.NewRow();
                            DRowSl["InspNo"] = Convert.ToString(com);
                            DRowSl["JobCardNo"] = Convert.ToString(txtsJobCardNo.Text);
                            DRowSl["ItemCode"] = Convert.ToString(TxtPartcode.Text);
                            DRowSl["MfgLocation"] = Convert.ToString(GrdSerialNo.Rows[i].Cells[0].Value);
                            DRowSl["BatchNo"] = Convert.ToString(GrdSerialNo.Rows[i].Cells[1].Value);
                            DRowSl["SerialNo"] = Convert.ToString(GrdSerialNo.Rows[i].Cells[2].Value);
                            DRowSl["BSlNo"] = Convert.ToString(GrdSerialNo.Rows[i].Cells[3].Value);
                            if (Convert.ToBoolean(GrdSerialNo.Rows[i].Cells[4].Value) == true)
                            {
                                DRowSl["Accepted"] = "1";
                            }
                            else
                            {
                                DRowSl["Accepted"] = "0";
                            }
                            DRowSl["SlNo"] = Convert.ToInt32(i + 1);
                            DtData5.Rows.Add(DRowSl);
                            DtAllocate5 = DtData5;
                        }
                    }
                   
                    PnlSerialNo.Visible = false;
                    groupBox1.Visible = false;
                    groupBox2.Visible = false;
                    groupBox3.Visible = false;
                    GrpJob.Visible = true;
                }
                else
                {
                    MessageBox.Show("Selected Quantity is not equal with Total Quantity", SW.strCompanyName);
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }

        }



        private void InnerDataDelMainSl(DataTable DT1, string JobCardNo)
        {
            try
            {
                string InspNo = Convert.ToString(TxtLocationCode.Text + "" + TxtInsNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {

                        if (DtData5.Rows[j - 1]["InspNo"].ToString() == InspNo &&   DtData5.Rows[j - 1]["JobCardNo"].ToString() == JobCardNo )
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


        private void BtnSlCancel_Click(object sender, EventArgs e)
        {
            PnlSerialNo.Visible = false;
            groupBox1.Visible = false;
            groupBox2.Visible = false;
            groupBox3.Visible = false;
            GrpJob.Visible = true;
        }

        private void FillInnerGridSl(DataTable DataTab, string st,string JobCardno)
        {
            try
            { 
                string str = null;
                str = DataTab.ToString();
                if (st == "DtData5")
                {

                    int inti = 0;
                    int intj = 0;
                    intj = DataTab.Rows.Count;
                    int intr = 0;
                    intr = 0;
                    GrdSerialNo.Rows.Clear();
                    for (inti = 0; inti <= intj - 1; inti++)
                    {
                        if ((DtData5.Rows[inti]["InspNo"].ToString() == TxtLocationCode.Text + TxtInsNo.Text + "/" + TxtAccYear.Text.Trim()) && (DtData5.Rows[inti]["JobCardNo"].ToString()==JobCardno.ToString() ))
                        {
                            GrdSerialNo.Rows.Add();
                            GrdSerialNo.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["MfgLocation"].ToString();
                            GrdSerialNo.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["BatchNo"].ToString();
                            GrdSerialNo.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["SerialNo"].ToString();
                            GrdSerialNo.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["BSlNo"].ToString();

                            if (Convert.ToInt32(DataTab.Rows[inti]["Accepted"]) == 1)
                            {
                                GrdSerialNo.Rows[intr].Cells[4].Value = true;
                            }
                            
                            
                            intr += 1;
                        }
                    }

                    SW.SWGridColor(GrdSerialNo);
                }
                // }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }



        private void GrdJobcard_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            DataTable DTSN = new DataTable();

            if (!string.IsNullOrEmpty(Convert.ToString(GrdJobcard.CurrentRow.Cells[2].Value)))
            {
                if (GrdJobcard.CurrentCell.ColumnIndex == 5 && Convert.ToDouble(GrdJobcard.CurrentRow.Cells[4].Value) > 0)
                {
                    // Rejection
                    try
                    {
                        digit();
                        if (Convert.ToDouble(GrdJobcard.CurrentRow.Cells[4].Value) > 0)
                        {
                            TxtRejPartNo.Text = TxtPartcode.Text;
                            TxtRejPartName.Text = TxtPartname.Text;
                            TxtRejInspNo.Text = TxtInsNo.Text;
                            TxtRejInspDt.Text = TxtInsdt.Text;
                            TxtQty.Text = Convert.ToDouble(GrdJobcard.CurrentRow.Cells[4].Value).ToString();
                            TxtRJjobcard.Text  = Convert.ToString(GrdJobcard.CurrentRow.Cells[0].Value);
                            Double _Po;
                            _Po = Convert.ToDouble(GrdJobcard.CurrentRow.Cells[4].Value);
                            if (_Po == 0)
                            {
                                MessageBox.Show("Rejected Quantity should not be Zero");
                                GrpRej.Visible = false;
                                  GrdJobcard.CurrentRow.Cells[4].Value = "0";
                            }
                            else
                            {
                                if (DtData1.Rows.Count >= 1)
                                {
                                    FillInnerGrid2(DtData1, "DtData1");
                                }
                                VisibleStatus();
                                BtnRework.Visible = false;
                                BtnJobcard.Visible = false;
                                BtnRej.Visible = false;
                                GrpRej.Visible = true;
                                GrpRej.Width = 637;
                                GrpRej.Height = 315;
                                GrpRej.Left = (this.Width / 2) - (GrpRej.Width / 2);
                                GrpRej.Top = (this.Height / 3) - (GrpRej.Height / 3);
                                GrdPreDeliveryIns.Visible = false;
                                GrpJob.Visible = false;
                                GrpRewrk.Visible = false;
                                PnlInspParameters.Visible = false;
                                flexparameters.Visible = false;
                                GrdRecInsp.Visible = false;
                                Dtp1.Visible = false;
                                BtnokRej.Visible = true;
                                LblDelRow.Visible = false;
                                BtnCancelrej.Visible = true;
                                groupBox1.Visible = false;
                                groupBox2.Visible = false;
                                groupBox3.Visible = false;
                                lblRowIns.Visible = false;
                                LblDelRow.Visible = false;
                            }
                        }
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show(ex.ToString());
                    }
                }
                if (GrdJobcard.CurrentCell.ColumnIndex == 7 && Convert.ToDouble(GrdJobcard.CurrentRow.Cells[6].Value) > 0)
                {
                    // Rework
                    try
                    {
                        digit();
                        if (Convert.ToDouble(GrdJobcard.CurrentRow.Cells[6].Value) > 0)
                        {
                            TxtRwPartNo.Text = TxtPartcode.Text;
                            TxtRwPartName.Text = TxtPartname.Text;
                            TxtRwInspNo.Text = TxtInsNo.Text;
                            TxtRwInspDt.Text = TxtInsdt.Text;
                            TxtReQty.Text = Convert.ToDouble(GrdJobcard.CurrentRow.Cells[6].Value).ToString();
                            TxtRWjobcard.Text = Convert.ToString(GrdJobcard.CurrentRow.Cells[0].Value);
                            txtAssPartNo.Text = "";
                            Double _Po;
                            _Po = Convert.ToDouble(GrdJobcard.CurrentRow.Cells[6].Value);
                            if (_Po == 0)
                            {

                                MessageBox.Show("Rework Quantity should not be Zero");
                                GrpRewrk.Visible = false;
                                 GrdJobcard.CurrentRow.Cells[6].Value = "0";
                            }
                            else
                            {
                                if (DtData2.Rows.Count >= 1)
                                {
                                    FillInnerGrid1(DtData2, "DtData2");
                                }

                                VisibleStatus();
                                PnlInspParameters.Visible = false;
                                flexparameters.Visible = false;
                                GrdRecInsp.Visible = false;
                                BtnJobcard.Visible = false;
                                BtnRework.Visible = false;
                                BtnRej.Visible = false;
                                GrdPreDeliveryIns.Visible = false;
                                GrpRej.Visible = false;
                                GrpRewrk.Visible = true;
                                GrpRewrk.Width = 900;
                                GrpRewrk.Height = 325;
                                GrpRewrk.Left = (this.Width / 2) - (GrpRewrk.Width / 2);
                                GrpRewrk.Top = (this.Height / 3) - (GrpRewrk.Height / 3);
                                GrpJob.Visible = false;
                                Dtp1.Visible = false;
                                BtnOkRW.Visible = true;
                                BtnCancelRw.Visible = true;
                                LblDelRow.Visible = false;
                                groupBox1.Visible = false;
                                groupBox2.Visible = false;
                                groupBox3.Visible = false;
                                lblRowIns.Visible = false;
                                LblDelRow.Visible = false;
                            }
                        }
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show(ex.Message.ToString());
                    }
                }
                if (GrdJobcard.CurrentCell.ColumnIndex == 12 && Convert.ToDouble(GrdJobcard.CurrentRow.Cells[2].Value) > 0)
                {

                    PnlSerialNo.Visible = true;
                    groupBox1.Visible = false;
                    groupBox2.Visible = false;
                    groupBox3.Visible = false;
                    GrpJob.Visible = false;


                    txtsJobCardNo.Text = Convert.ToString(GrdJobcard.CurrentRow.Cells[0].Value);
                    txtSProductCode.Text = Convert.ToString(TxtPartcode.Text);
                    txtSProductName.Text = Convert.ToString(TxtPartname.Text);
                    txtsJobCardQty.Text = Convert.ToString(GrdJobcard.CurrentRow.Cells[2].Value);

                    if (BtnSubmit.Text == "&Submit")
                    {
                        string Item1;
                        if (ChkSemiFinished.Checked == true)
                        {
                             Item1 = SW.SWGet_Name("ItemCode", "Tbl_FlowProcessDt", "RetItemCode", TxtPartcode.Text);
                        }
                        else
                        {
                            Item1 = TxtPartcode.Text;
                        }
                            

                        DataTable dt = new DataTable();
                        dt = BL.PreDeliveryInspSelect("SerialNo", txtsJobCardNo.Text, "", TxtLocationCode.Text, Item1, 0, "", "", "", "", "", "");
                        GrdSerialNo.Rows.Clear();
                        if (dt.Rows.Count > 0)
                        {
                            for (int i = 0; i < dt.Rows.Count; i++)
                            {
                                GrdSerialNo.Rows.Add();
                                GrdSerialNo.Rows[i].Cells[0].Value = dt.Rows[i]["MfgLocation"].ToString();
                                GrdSerialNo.Rows[i].Cells[1].Value = dt.Rows[i]["BatchNo"].ToString();
                                GrdSerialNo.Rows[i].Cells[2].Value = dt.Rows[i]["SerialNo"].ToString();
                                GrdSerialNo.Rows[i].Cells[3].Value = dt.Rows[i]["BSlNo"].ToString();
                                 
                            }
                        }
                       


                      #region Manual Process

                        //DtData3.Rows.Clear();
                        //for (int i = 0; i < GrdJobcard.RowCount - 1; i++)
                        //{
                        //    string com = TxtLocationCode.Text + TxtInsNo.Text + "/" + TxtAccYear.Text;
                        //    DRow3 = DtData3.NewRow();
                        //    DRow3["InspNo"] = Convert.ToString(com);
                        //    DRow3["JobCardNo"] = Convert.ToString(GrdJobcard.Rows[i].Cells[0].Value);
                        //    DRow3["JobCardQty"] = Convert.ToString(GrdJobcard.Rows[i].Cells[1].Value);
                        //    DRow3["AcceptedQty"] = Convert.ToDouble(GrdJobcard.Rows[i].Cells[2].Value);
                        //    DRow3["ConAcceptedQty"] = "0";
                        //    DRow3["RejQty"] = "0";
                        //    DRow3["RwQty"] = "0";
                        //    DRow3["MfgLocation"] = Convert.ToString(GrdJobcard.Rows[i].Cells[6].Value);
                        //    DRow3["BatchNo"] = Convert.ToString(GrdJobcard.Rows[i].Cells[7].Value);
                        //    DRow3["StartNo"] = Convert.ToDouble(GrdJobcard.Rows[i].Cells[8].Value);
                        //    DRow3["EndNo"] = Convert.ToDouble(GrdJobcard.Rows[i].Cells[9].Value);
                        //    DRow3["SINO"] = Convert.ToInt32(i + 1);
                        //    DtData3.Rows.Add(DRow3);
                        //    DtAllocate3 = DtData3;

                        //}


                        //DTSN = BL.FinalSerialNoSelect(Convert.ToString(TxtLocationCode.Text + TxtInsNo.Text + "/" + TxtAccYear.Text), DtAllocate3, "SlNo", txtsJobCardNo.Text);

                        //GrdSerialNo.Rows.Clear();
                        //if (DTSN.Rows.Count > 0)
                        //{
                        //    for (int i = 0; i < DTSN.Rows.Count; i++)
                        //    {
                        //        GrdSerialNo.Rows.Add();
                        //        GrdSerialNo.Rows[i].Cells[0].Value = DTSN.Rows[i]["MfgLocation"].ToString();
                        //        GrdSerialNo.Rows[i].Cells[1].Value = DTSN.Rows[i]["BatchNo"].ToString();
                        //        GrdSerialNo.Rows[i].Cells[2].Value = DTSN.Rows[i]["SerialNo"].ToString();
                        //        GrdSerialNo.Rows[i].Cells[3].Value = DTSN.Rows[i]["BSlNo"].ToString();

                        //    }
                        //}

                        #endregion
                        
                   }

                    else
                    {
                        if (DtData5.Rows.Count >= 1)
                        {
                            FillInnerGridSl(DtData5, "DtData5",txtsJobCardNo.Text);
                          
                        }
                    }
                }

            }

        }

        private void GrdSerialNo_KeyDown(object sender, KeyEventArgs e)
        {
            if (GrdSerialNo.CurrentCell.ColumnIndex == 3 || GrdSerialNo.CurrentCell.ColumnIndex == 4)
            {
                CellCalc();
            }

             
        }

        private void TxtInsdt_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void GrdSerialNo_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdSerialNo.CurrentCell.ColumnIndex == 4)
            {
                CellCalc();
            }
        }

        private void GrdSerialNo_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdSerialNo.CurrentCell.ColumnIndex == 4)
            {
                CellCalc();
            }
        }

        private void GrdSerialNo_Validated(object sender, EventArgs e)
        {
            
            CellCalc();
             
        }

        private void txtLotQty_Leave(object sender, EventArgs e)
        {
            if (Convert.ToDouble(txtLotQty.Text) > 0)
            {
                if ((Convert.ToDouble(txtTotQty.Text)) < Convert.ToDouble(txtLotQty.Text))
                {
                    MessageBox.Show("Inspection Quantity should not be greater then Pending Quantity", SW.strCompanyName);
                    txtLotQty.Text = "0";
                    return;
                }
            }
            double Mm = 0.00;
            if (Convert.ToDouble(TxtRejQty.Text) == 0 && Convert.ToDouble(TxtReworkqty.Text) == 0)
            {
                TxtAccqty.Text = txtLotQty.Text;
            }
            else
            {

                Mm = Convert.ToDouble(txtLotQty.Text) + Convert.ToDouble(TxtRejQty.Text) + Convert.ToDouble(TxtReworkqty.Text);


                //TxtAccqty.Text = Tt.ToString();
            }
            
        }

        private void TxtLocName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("selectLocation");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDeliveryInsp");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocName_Enter(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocName.Text == "Press F1 For Help")
                {
                    TxtLocName.Text = "";
                    TxtLocName.ForeColor = Color.Black;

                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtLocName_Leave(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocName.Text.Length == 0)
                {
                    TxtLocName.Text = "Press F1 For Help";
                    TxtLocName.ForeColor = Color.LightGray;

                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtLocName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("selectLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDeliveryInsp");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
                e.Handled = true;
                TxtLocCode.Clear();
                TxtLocName.Clear();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("selectLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDeliveryInsp");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                TxtLocCode.Clear();
                TxtLocName.Clear();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtProName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Item");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDeliveryInsp");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtProName_Enter(object sender, EventArgs e)
        {
            try
            {
                if (TxtProName.Text == "Press F1 For Help")
                {
                    TxtProName.Text = "";
                    TxtProName.ForeColor = Color.Black;

                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtProName_Leave(object sender, EventArgs e)
        {
            try
            {
                if (TxtProName.Text.Length == 0)
                {
                    TxtProName.Text = "Press F1 For Help";
                    TxtProName.ForeColor = Color.LightGray;

                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtProName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int KeyDown = (int)Keys.F1;
                if ((int)e.KeyCode == KeyDown)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDeliveryInsp");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
                e.Handled = true;
                TxtProCode.Clear();
                TxtProName.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtProName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDeliveryInsp");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                TxtProCode.Clear();
                TxtProName.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFrom_Enter(object sender, EventArgs e)
        {
            try
            {
                //LblSDate.Visible = false;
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
                //LblSDate.Visible = false;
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
            if (TxtFrom.Text != "")
            {
                if (Convert.ToDateTime(TxtFrom.Text) > SW.SWDateNow())
                {
                    MessageBox.Show("Date should not be greater then current date", CompanyName);
                    TxtFrom.Clear();

                    return;
                }
            }
        }

        private void DTP3_ValueChanged_1(object sender, EventArgs e)
        {
            try
            {
                TxtFrom.Text = Convert.ToDateTime(DTP3.Text).ToString("dd/MM/yyyy");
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
                //LblSDate.Visible = false;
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

        private void TxtTo_Leave(object sender, EventArgs e)
        {
            try
            {
                //LblSDate.Visible = false;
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

        private void DTP4_Validated(object sender, EventArgs e)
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

        private void DTP4_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtTo.Text = Convert.ToDateTime(DTP4.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            //GrdRecp1.Rows.Clear();
            Emt();
            DataTable DtFill = new DataTable();
            DtFill = BL.PreDeliveryInspSelect("FillGrid1", TxtInsp1.Text, "", "", "", 0, TxtProCode.Text, Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy"), Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy"), TxtLocCode.Text, "", "");
            GrdRecp1.DataSource = DtFill;
            //int row = DtFill.Rows.Count;
            //GrdRecp1.Rows.Clear();
            //for (int i = 0; i < row; i++)
            //{
            //    GrdRecp1.Rows.Add();
            //    GrdRecp1.Rows[i].Cells[0].Value = DtFill.Rows[i]["InspNo"].ToString();
            //    GrdRecp1.Rows[i].Cells[1].Value = Convert.ToDateTime(DtFill.Rows[i]["InspDt"]).ToString("dd/MM/yyyy");
            //    GrdRecp1.Rows[i].Cells[2].Value = DtFill.Rows[i]["PartNo"].ToString();
            //    GrdRecp1.Rows[i].Cells[3].Value = DtFill.Rows[i]["PartName"].ToString();

            //}
            ShowDetails();
        }



        private bool ChkSlChecking()
        {

            bool Flag = true;


            DataTable DT = new DataTable();
            DT = BL.FinalSerialNoChecking("", DtData5, TxtPartcode.Text, TxtLocationCode.Text, "SlNo");
            int row = DT.Rows.Count;
            if (row > 0)
            {
                if (Convert.ToString(DT.Rows[0]["Result"]) == "OK")
                {
                    Flag = true;
                }
                else
                {
                    MessageBox.Show("This Serial No " + Convert.ToString(DT.Rows[0]["Result"]) + "  Already Inspection", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    Flag = false;
                }
            }


            DT.Rows.Clear();
            DT = BL.FinalSerialNoChecking("", DtData5, TxtPartcode.Text, TxtLocationCode.Text, "SlCount");
            row = DT.Rows.Count;
            if (row > 0)
            {
                if (Convert.ToInt16(DT.Rows[0]["SlCount"]) == Convert.ToInt16(TxtAccqty.Text))
                {
                    Flag = true;
                }
                else
                {
                    MessageBox.Show("Serail No Mismatch", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    Flag = false;
                }
            }


            return Flag;
        }

        private void GrdSerialNo_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdSerialNo);
        }

        private void GrdSerialNo_CellMouseClick(object sender, DataGridViewCellMouseEventArgs e)
        {
            if (GrdSerialNo.CurrentCell.ColumnIndex == 3 || GrdSerialNo.CurrentCell.ColumnIndex == 4)
            {
                CellCalc();
            }

        }

        private void BtnDrawUpload_Click(object sender, EventArgs e)
        {
            PnlUpload.Visible = true;
            PnlUpload.BringToFront();
        }

        private void BtnBrowse1_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtInsNo.Text) != "")
            {
                DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
                if (result == DialogResult.OK) // Test result.
                {
                    string file = openFileDialog1.FileName;
                    String filename = DialogResult.ToString();
                    TxtCert1.Text = file;
                    FileExtension = Path.GetExtension(Convert.ToString(TxtCert1.Text));
                }
            }
        }

        private void BtnPreview1_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtInsNo.Text) != "")
            {
                if (Convert.ToString(TxtCert1.Text) != "")
                {
                    DataSet DS = new DataSet();
                    DS = BL.Salessettingscreen("Selecthd", "");
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        if (Convert.ToString(DS.Tables[0].Rows[0]["AttchDoc"]) == "1")
                        {
                            if (Convert.ToString(TxtCert1.Text) != "")
                            {
                                string PAth = Convert.ToString(TxtCert1.Text);
                                string targetURL = "http:" + PAth;
                                System.Diagnostics.Process.Start(targetURL);
                                //System.Diagnostics.Process.Start(Convert.ToString(GrdFeasibilityRev.CurrentRow.Cells[4].Value));
                            }
                        }
                        else
                        {
                            System.Diagnostics.Process.Start(Convert.ToString(TxtCert1.Text));
                        }
                    }
                    else
                    {
                        System.Diagnostics.Process.Start(Convert.ToString(TxtCert1.Text));
                    }
                }
            }
        }

        private void BtnBrowse2_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtInsNo.Text) != "")
            {
                DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
                if (result == DialogResult.OK) // Test result.
                {
                    string file = openFileDialog1.FileName;
                    String filename = DialogResult.ToString();
                    TxtCert2.Text = file;
                    FileExtension = Path.GetExtension(Convert.ToString(TxtCert2.Text));
                }
            }
        }

        private void BtnPreview2_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtInsNo.Text) != "")
            {
                if (Convert.ToString(TxtCert2.Text) != "")
                {
                    DataSet DS = new DataSet();
                    DS = BL.Salessettingscreen("Selecthd", "");
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        if (Convert.ToString(DS.Tables[0].Rows[0]["AttchDoc"]) == "1")
                        {
                            if (Convert.ToString(TxtCert2.Text) != "")
                            {
                                string PAth = Convert.ToString(TxtCert2.Text);
                                string targetURL = "http:" + PAth;
                                System.Diagnostics.Process.Start(targetURL);
                                //System.Diagnostics.Process.Start(Convert.ToString(GrdFeasibilityRev.CurrentRow.Cells[4].Value));
                            }
                        }
                        else
                        {
                            System.Diagnostics.Process.Start(Convert.ToString(TxtCert2.Text));
                        }
                    }
                    else
                    {
                        System.Diagnostics.Process.Start(Convert.ToString(TxtCert2.Text));
                    }
                }
            }
        }

        private void BtnBrowse3_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtInsNo.Text) != "")
            {
                DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
                if (result == DialogResult.OK) // Test result.
                {
                    string file = openFileDialog1.FileName;
                    String filename = DialogResult.ToString();
                    TxtCert3.Text = file;
                    FileExtension = Path.GetExtension(Convert.ToString(TxtCert3.Text));
                }
            }
        }

        private void BtnPreview3_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtInsNo.Text) != "")
            {
                if (Convert.ToString(TxtCert3.Text) != "")
                {
                    DataSet DS = new DataSet();
                    DS = BL.Salessettingscreen("Selecthd", "");
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        if (Convert.ToString(DS.Tables[0].Rows[0]["AttchDoc"]) == "1")
                        {
                            if (Convert.ToString(TxtCert3.Text) != "")
                            {
                                string PAth = Convert.ToString(TxtCert3.Text);
                                string targetURL = "http:" + PAth;
                                System.Diagnostics.Process.Start(targetURL);
                                //System.Diagnostics.Process.Start(Convert.ToString(GrdFeasibilityRev.CurrentRow.Cells[4].Value));
                            }
                        }
                        else
                        {
                            System.Diagnostics.Process.Start(Convert.ToString(TxtCert3.Text));
                        }
                    }
                    else
                    {
                        System.Diagnostics.Process.Start(Convert.ToString(TxtCert3.Text));
                    }
                }
            }
        }

        private void BtnBrowse4_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtInsNo.Text) != "")
            {
                DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
                if (result == DialogResult.OK) // Test result.
                {
                    string file = openFileDialog1.FileName;
                    String filename = DialogResult.ToString();
                    TxtCert4.Text = file;
                    FileExtension = Path.GetExtension(Convert.ToString(TxtCert4.Text));
                }
            }
        }

        private void BtnPreview4_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtInsNo.Text) != "")
            {
                if (Convert.ToString(TxtCert4.Text) != "")
                {
                    DataSet DS = new DataSet();
                    DS = BL.Salessettingscreen("Selecthd", "");
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        if (Convert.ToString(DS.Tables[0].Rows[0]["AttchDoc"]) == "1")
                        {
                            if (Convert.ToString(TxtCert4.Text) != "")
                            {
                                string PAth = Convert.ToString(TxtCert4.Text);
                                string targetURL = "http:" + PAth;
                                System.Diagnostics.Process.Start(targetURL);
                                //System.Diagnostics.Process.Start(Convert.ToString(GrdFeasibilityRev.CurrentRow.Cells[4].Value));
                            }
                        }
                        else
                        {
                            System.Diagnostics.Process.Start(Convert.ToString(TxtCert4.Text));
                        }
                    }
                    else
                    {
                        System.Diagnostics.Process.Start(Convert.ToString(TxtCert4.Text));
                    }
                }
            }
        }

        private void BtnBrowse5_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtInsNo.Text) != "")
            {
                DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
                if (result == DialogResult.OK) // Test result.
                {
                    string file = openFileDialog1.FileName;
                    String filename = DialogResult.ToString();
                    TxtCert5.Text = file;
                    FileExtension = Path.GetExtension(Convert.ToString(TxtCert5.Text));
                }
            }
        }

        private void BtnPreview5_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtInsNo.Text) != "")
            {
                if (Convert.ToString(TxtCert5.Text) != "")
                {
                    DataSet DS = new DataSet();
                    DS = BL.Salessettingscreen("Selecthd", "");
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        if (Convert.ToString(DS.Tables[0].Rows[0]["AttchDoc"]) == "1")
                        {
                            if (Convert.ToString(TxtCert5.Text) != "")
                            {
                                string PAth = Convert.ToString(TxtCert5.Text);
                                string targetURL = "http:" + PAth;
                                System.Diagnostics.Process.Start(targetURL);
                                //System.Diagnostics.Process.Start(Convert.ToString(GrdFeasibilityRev.CurrentRow.Cells[4].Value));
                            }
                        }
                        else
                        {
                            System.Diagnostics.Process.Start(Convert.ToString(TxtCert5.Text));
                        }
                    }
                    else
                    {
                        System.Diagnostics.Process.Start(Convert.ToString(TxtCert5.Text));
                    }
                }
            }
        }

        private void BtnUpload_Click(object sender, EventArgs e)
        {
            if (TxtCert1.Text != "")
            {
                String Path = Convert.ToString(TxtCert1.Text);
                string item = Convert.ToString(TxtLocationCode.Text + TxtInsNo.Text + '-' + TxtAccYear.Text + "-1");
                FileCopy(Path, item);
                TxtCert1.Text = Convert.ToString(UplodeFile);
            }
            if (TxtCert2.Text != "")
            {
                String Path = Convert.ToString(TxtCert2.Text);
                string item = Convert.ToString(TxtLocationCode.Text + TxtInsNo.Text + '-' + TxtAccYear.Text + "-2");
                FileCopy(Path, item);
                TxtCert2.Text = Convert.ToString(UplodeFile);
            }
            if (TxtCert3.Text != "")
            {
                String Path = Convert.ToString(TxtCert3.Text);
                string item = Convert.ToString(TxtLocationCode.Text + TxtInsNo.Text + '-' + TxtAccYear.Text + "-3");
                FileCopy(Path, item);
                TxtCert3.Text = Convert.ToString(UplodeFile);
            }
            if (TxtCert4.Text != "")
            {
                String Path = Convert.ToString(TxtCert4.Text);
                string item = Convert.ToString(TxtLocationCode.Text + TxtInsNo.Text + '-' + TxtAccYear.Text + "-4");
                FileCopy(Path, item);
                TxtCert4.Text = Convert.ToString(UplodeFile);
            }
            if (TxtCert5.Text != "")
            {
                String Path = Convert.ToString(TxtCert5.Text);
                string item = Convert.ToString(TxtLocationCode.Text + TxtInsNo.Text + '-' + TxtAccYear.Text + "-5");
                FileCopy(Path, item);
                TxtCert5.Text = Convert.ToString(UplodeFile);
            }
            MessageBox.Show("File Uploaded Successfully", SW.strCompanyName);
            PnlUpload.Visible = false;
        }

        private void BtnUpCancel_Click(object sender, EventArgs e)
        {
            PnlUpload.Visible = false;
        }

        private void FileCopy(string filepath, string Item)
        {
            try
            {
                  DataSet DS = new DataSet();
                         DS = BL.Salessettingscreen("Selecthd", "");
                           int row = DS.Tables[0].Rows.Count;
                           if (row > 0)
                           {
                               if (Convert.ToString(DS.Tables[0].Rows[0]["AttchDoc"]) == "1")
                               {
                                   if (Convert.ToString(filepath) != "")
                                   {
                                       string sp = filepath;
                                       string[] sps;
                                       sps = sp.Split(".".ToCharArray());
                                       string fileName = Item;
                                       string sourcePath = filepath;
                                       string targetPath = MdlAuto.IMAGEPATH;
                                       string sourceFile = System.IO.Path.Combine(sourcePath);
                                       UplodeFile = System.IO.Path.Combine(sourcePath);
                                       string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());
                                       if (!System.IO.Directory.Exists(targetPath))
                                       {
                                           System.IO.Directory.CreateDirectory(targetPath);
                                       }
                                       UplodeFile = destFile;
                                       string ExsitFile = MdlAuto.IMAGEPATH + fileName + "." + sps.Last();
                                       string File = Path.GetFileName(ExsitFile);

                                       if (File == fileName + "." + sps.Last())
                                       {
                                           try
                                           {
                                               System.IO.File.Delete(ExsitFile);
                                           }
                                           catch (IOException iox)
                                           {
                                               Console.WriteLine(iox.Message);
                                           }
                                       }
                                       System.IO.File.Copy(sourceFile, destFile, true);
                                   }
                               }
                               else
                               {
                                   if (Convert.ToString(filepath) != "")
                                   {
                                       //string com = TxtLocationCode.Text + TxtInsNo.Text + '-' + TxtAccYear.Text;
                                       string sp = filepath;
                                       string[] sps;
                                       sps = sp.Split(".".ToCharArray());
                                       string fileName = Item;

                                       string sourcePath = filepath;
                                       string targetPath = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "\\Attached Documents\\PreDeliveryInspection";

                                       string sourceFile = System.IO.Path.Combine(sourcePath);
                                       UplodeFile = System.IO.Path.Combine(sourcePath);
                                       string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                                       if (!System.IO.Directory.Exists(targetPath))
                                       {
                                           System.IO.Directory.CreateDirectory(targetPath);
                                       }
                                       UplodeFile = destFile;

                                       string ExsitFile = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "\\Attached Documents\\PreDeliveryInspection\\" + fileName + "." + sps.Last();
                                       string File = Path.GetFileName(ExsitFile);

                                       if (File == fileName + "." + sps.Last())
                                       {
                                           try
                                           {
                                               System.IO.File.Delete(ExsitFile);
                                           }
                                           catch (IOException iox)
                                           {
                                               Console.WriteLine(iox.Message);
                                           }
                                       }
                                       System.IO.File.Copy(sourceFile, destFile, true);
                                   }
                               }
                           }
                           else
                           {
                               if (Convert.ToString(filepath) != "")
                               {
                                   //string com = TxtLocationCode.Text + TxtInsNo.Text + '-' + TxtAccYear.Text;
                                   string sp = filepath;
                                   string[] sps;
                                   sps = sp.Split(".".ToCharArray());
                                   string fileName = Item;

                                   string sourcePath = filepath;
                                   string targetPath = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "\\Attached Documents\\PreDeliveryInspection";

                                   string sourceFile = System.IO.Path.Combine(sourcePath);
                                   UplodeFile = System.IO.Path.Combine(sourcePath);
                                   string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                                   if (!System.IO.Directory.Exists(targetPath))
                                   {
                                       System.IO.Directory.CreateDirectory(targetPath);
                                   }
                                   UplodeFile = destFile;

                                   string ExsitFile = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "\\Attached Documents\\PreDeliveryInspection\\" + fileName + "." + sps.Last();
                                   string File = Path.GetFileName(ExsitFile);

                                   if (File == fileName + "." + sps.Last())
                                   {
                                       try
                                       {
                                           System.IO.File.Delete(ExsitFile);
                                       }
                                       catch (IOException iox)
                                       {
                                           Console.WriteLine(iox.Message);
                                       }
                                   }
                                   System.IO.File.Copy(sourceFile, destFile, true);
                               }
                           }
            }
            catch (System.IO.IOException e)
            {
                Console.WriteLine(e.Message);
                return;
            }
        }

        private void TxtPartcode_TextChanged(object sender, EventArgs e)
        {
            if (TxtPartcode.Text != "")
            {
                BtnDrawUpload.Enabled = true;
            }
            else
            {
                BtnDrawUpload.Enabled = false;
            }
        }

        private void GrdPreDeliveryIns_DataError(object sender, DataGridViewDataErrorEventArgs e)
        {
            SW.CopyAndPasteErrorHandle("",GrdPreDeliveryIns, e);
        }

        private void txtLotQty_TextAlignChanged(object sender, EventArgs e)
        {

        }


        private bool ChkStockQtyCheck()
        {
            bool retchkqty = true;
            double JobcardQty, AccQty, StockQty, OldQty;
            string JobCardNo, FGCode, ItemCode;

            if (DtData3.Rows.Count > 0)
            {
                for (int i = 0; i < DtData3.Rows.Count; i++)
                {

                    StockQty = 0; AccQty = 0; OldQty = 0;
                    JobCardNo = DtData3.Rows[i]["JobCardNo"].ToString();
                    ItemCode = TxtPartcode.Text;
                    JobcardQty = Convert.ToDouble(DtData3.Rows[i]["JobCardQty"]);


                    DataTable DT = new DataTable();
                    DT = BL.PreDeliveryInspSelect("PartStockNewCheck", JobCardNo, TxtAccYear.Text, TxtLocationCode.Text, TxtPartcode.Text, 0, "", "", "", "", "", "");
                    if (DT.Rows.Count > 0)
                    {
                        if (DT.Rows[0]["Qty"] != DBNull.Value)
                        {
                            StockQty = Convert.ToDouble(DT.Rows[0]["Qty"]);
                        }
                    }

                    if (StrAction == "Update")
                    {
                        DT.Rows.Clear();
                        DT = BL.PreDeliveryInspSelect("PartStockNewCheckUpdate", TxtLocationCode.Text + TxtInsNo.Text + "/" + TxtAccYear.Text, TxtAccYear.Text, TxtLocationCode.Text, TxtPartcode.Text, 0, JobCardNo, "", "", "", "", "");
                        if (DT.Rows.Count > 0)
                        {
                            if (DT.Rows[0]["AcceptedQty"] != DBNull.Value)
                            {
                                OldQty = Convert.ToDouble(DT.Rows[0]["AcceptedQty"]);
                            }
                        }
                    }

                    if (JobcardQty > StockQty + OldQty)
                    {
                        MessageBox.Show("Available Jobcard Qty in " + " " + JobCardNo + " " + "is" + " " + Convert.ToDouble(StockQty + OldQty) + " " + "Please refresh the Process", SW.strCompanyName);
                        retchkqty = false;
                        break;
                    }
                }
            }
            return retchkqty;

        }

        private void GrdRecp1_Sorted(object sender, EventArgs e)
        {
            SW.SWRowHeaderNo(GrdRecp1);
        }

        private void ChkSemiFinished_CheckedChanged(object sender, EventArgs e)
        {
            TxtProCode.Clear();
            TxtProName.Clear();
        }

        private void GrdPreDeliveryIns_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void GrdJobcard_Validating(object sender, CancelEventArgs e)
        {
            Calculation();
             
        }

        private void BtnClose_Click(object sender, EventArgs e)
        {
            groupBox4.Visible = false;
        }

        private void TxtMGrnno_MouseClick(object sender, MouseEventArgs e)
        {
            groupBox4.Visible = true ;
        }

        private void CalculateLotNo()
        {
            try
            {
             

                String JobcardNo = Convert.ToString(GrdJobcard.CurrentRow.Cells[0].Value);
                Double JobQty = Convert.ToDouble(GrdJobcard.CurrentRow.Cells[1].Value);
                Double AccQty = Convert.ToDouble(GrdJobcard.CurrentRow.Cells[2].Value);
                String LotNo = Convert.ToString(GrdJobcard.CurrentRow.Cells[9].Value);

                DataTable dt = new DataTable();

                dt = BL.PreDeliveryInspSelect("LOTNo", JobcardNo, TxtAccYear.Text, TxtLocationCode.Text, TxtPartcode.Text, 0, LotNo, "", "", "", "", "");

                if (dt.Rows.Count > 0)
                {
                    ActualQuanNew = Convert.ToDouble(dt.Rows[0]["Qty"]);
                }

                if (JobQty > ActualQuanNew)
                {
                    MessageBox.Show("Jobcard Quantity Should not be greater than " + " " + ActualQuanNew + " ", SW.strCompanyName);
                    GrdJobcard.CurrentRow.Cells[1].Value = ActualQuanNew;
                    return ;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdJobcard_Validated(object sender, EventArgs e)
        {
           // CalculateLotNo();
        }

        private void GrdJobcard_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
           // CalculateLotNo();
        }

        private void GrdJobcard_CellValidated(object sender, DataGridViewCellEventArgs e)
        {
          //  CalculateLotNo();
        }

        private void TxtAccqty_Leave(object sender, EventArgs e)
        {
            DisplayDynamicPara(TxtAccqty.Text);
        }

        private void BtnPrevious_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = 1;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid();
        }

        private void BtnFirst_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex > 1)
            {
                this.CurrentPageIndex--;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid();
            }
        }

        private void BtnNext_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex < this.TotalPage)
            {
                this.CurrentPageIndex++;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid();
            }
        }

        private void BtnLast_Click(object sender, EventArgs e)
        {

            this.CurrentPageIndex = TotalPage;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid();
        }

        private void TxtPageNo_TextChanged(object sender, EventArgs e)
        {
            if (GrdRecp1.Rows.Count > 1)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
                    if (Convert.ToInt32(TxtPageNo.Text) > TotalPage)
                    {
                        MessageBox.Show("Maximum pages are " + TotalPage + "");

                        if (this.TotalPage > 0)
                        {
                            this.CurrentPageIndex = 1;
                            TxtPageNo.Text = CurrentPageIndex.ToString();
                        }
                    }
                }
                else
                {
                    TxtPageNo.Clear();
                    TxtPageNo.Focus();
                }
            }
        }

        private void TxtPageNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.PageNoNumeric(TxtPageNo, e);
        }

        private void TxtPageNo_Validated(object sender, EventArgs e)
        {
            if (Convert.ToDouble(GrdRecp1.Rows.Count) > 2)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
                }
            }
        }

        private void BtnGo_Click(object sender, EventArgs e)
        {
            if (GrdRecp1.Rows.Count > 1)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    if (Convert.ToInt32(TxtPageNo.Text) - 1 < this.TotalPage)
                    {
                        CurrentPageIndex = Convert.ToInt32(TxtPageNo.Text);
                        FillGrid();
                    }
                }
                else
                {
                    MessageBox.Show("Page Number Should Not be Empty");
                }
            }


        }

        private void CmbPageSize_SelectedIndexChanged(object sender, EventArgs e)
        {
            CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
            this.CurrentPageIndex = 1;
            Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
            if (this.TotalPage > 0)
            {
                TxtPageNo.Text = "1";
            }

            FillGrid();
            TxtPageNo_Validated("", e);
            BtnShowAll.Focus();
        }

        private void CalculateTotalPages(int PageSize)
        {
            DataTable dt = new DataTable();
            dt = BL.PreDeliveryInspSelect("FillGrid2", "", MdlAuto.StrAccYear, "", "", 0, "", "", "", "", "", "");
            int rowCount = dt.Rows.Count;
            this.TotalPage = rowCount / PageSize;
            if (rowCount % PageSize > 0) // if remainder is more than  zero 
            {
                this.TotalPage += 1;
            }
        }

        private void BtnRpt_Click(object sender, EventArgs e)
        {
            String JobcardNo = "";
            String InspecNo = "";

            //if (BtnSubmit.Text == "&Submit")
            //{
            //    InspecNo = TxtLocationCode.Text + TxtInsNo.Text + "/" + TxtAccYear.Text;
            //}

            //if (BtnSubmit.Text == "&Update")

            //{
            JobcardNo = Convert.ToString(DtData3.Rows[0]["JobCardNo"]);
                string GRNNO = SW.SWGet_Name("MGrnno", "ViwBellowsGrn", "JobCardNo", JobcardNo.ToString());
                DataTable Dtinsp = new DataTable();
                Dtinsp = BL.GETSUPPINSPDelete("SelectINSpection", GRNNO, "", "", "", "", "", "", "", "", MdlAuto.StrAccYear, "", "");
                int row1 = Dtinsp.Rows.Count;
                if (row1 > 0)
                {
                    InspecNo = Dtinsp.Rows[0]["InspNo"].ToString();
                }

            //}
            if (JobcardNo != "")
            {
               
               
                FrmRepNew RepNew = new FrmRepNew();
                ReportAssign("RawMaterialInsp(TestReport)", "ViwBellowsGrn", "Reports\\TestReport(SuppInsp).rpt", "InspNo", "Work Order No", "Reports\\TestReport(SuppInsp).rpt", "", "", 0, "", 0, 0, 0, "", "", "", "", 0, "RawMaterialInsp(TestReport)", 1);
                //  ReportAssign("Bellows Material Analysis Report", "ViwBellowsGrn", "Reports\\MB.rpt", "JobCardNo", "Work Order No", "Reports\\MB.rpt", "MGrnno", "Grn no", 0, "MGrnno", 0, 1, 0, "SubItemCode", "Item Code", "", "", 0, "Material Analysis Report", 1);
                RepNew.strFormula = (("({" + MdlAuto.StrTbName + ".") + MdlAuto.StrKeyFld + "} = '") + InspecNo + "')";
                FrmRptView frmrep1 = new FrmRptView("Reports//TestReport(SuppInsp).rpt", RepNew.strFormula, "all", "", "", 0, "");
                frmrep1.Show();


                //String Invoice = TxtTermsType.Text;
                //string GRNNO = SW.SWGet_Name("MGrnno", "ViwBellowsGrn", "JobCardNo", Invoice.ToString());
                DataTable DtFill = new DataTable();
                DtFill = BL.GETSUPPINSPDelete("SelectMgrnInvoice", InspecNo, "", "", "", "", "", "", "", "", MdlAuto.StrAccYear, "", "");
                int row = DtFill.Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {

                        if (Convert.ToString(DtFill.Rows[i]["CertNo1"]) != "")
                        {
                            System.Diagnostics.Process.Start(Convert.ToString(DtFill.Rows[i]["CertNo1"]));
                        }
                        if (Convert.ToString(DtFill.Rows[i]["CertNo2"]) != "")
                        {
                            System.Diagnostics.Process.Start(Convert.ToString((DtFill.Rows[i]["CertNo2"])));
                        }
                        if (Convert.ToString(DtFill.Rows[i]["CertNo3"]) != "")
                        {
                            System.Diagnostics.Process.Start(Convert.ToString((DtFill.Rows[i]["CertNo3"])));
                        }
                        if (Convert.ToString(DtFill.Rows[i]["CertNo4"]) != "")
                        {
                            System.Diagnostics.Process.Start(Convert.ToString((DtFill.Rows[i]["CertNo4"])));
                        }
                        if (Convert.ToString(DtFill.Rows[i]["CertNo5"]) != "")
                        {
                            System.Diagnostics.Process.Start(Convert.ToString((DtFill.Rows[i]["CertNo5"])));
                        }


                    }
                }
             


                //FrmRepNew RepNew = new FrmRepNew();
                ReportAssign("DyePenetrantExam", "ViwDyePenetrantRpt", "Reports\\DyePene.rpt", "JobCardNo", "Work Order No", "Reports\\DyePene.rpt", "", " ", 0, "", 0, 0, 0, "", " ", "", "", 0, "Dye Penetrant Exam", 1);
                RepNew.strFormula = (("({" + MdlAuto.StrTbName + ".") + MdlAuto.StrKeyFld + "} = '") + JobcardNo + "')";
                FrmRptView frmrep2 = new FrmRptView("Reports//DyePene.rpt", RepNew.strFormula, "all", "", "", 0, "");
                frmrep2.Show();
      

                // FrmRepNew RepNew = new FrmRepNew();
                ReportAssign("HeliumTestReport", "ViwHeliumRpt", "Reports\\LeakTest.rpt", "JobCardNo", "Work Order No", "Reports\\LeakTest.rpt", "", " ", 0, "", 0, 0, 0, "", " ", "", "", 0, "Dye Penetrant Exam", 1);
                RepNew.strFormula = (("({" + MdlAuto.StrTbName + ".") + MdlAuto.StrKeyFld + "} = '") + JobcardNo + "')";
                FrmRptView frmrep3 = new FrmRptView("Reports//LeakTest.rpt", RepNew.strFormula, "all", "", "", 0, "");
                frmrep3.Show();
            
                // FrmRepNew RepNew = new FrmRepNew();
                ReportAssign("SpringRateReport", "ViwSpringRateRpt", "Reports\\StringRate.rpt", "JobCardNo", "Work Order No", "Reports\\StringRate.rpt", "", " ", 0, "", 0, 0, 0, "", " ", "", "", 0, "Dye Penetrant Exam", 1);
                RepNew.strFormula = (("({" + MdlAuto.StrTbName + ".") + MdlAuto.StrKeyFld + "} = '") + JobcardNo + "')";
                FrmRptView frmrep4 = new FrmRptView("Reports//StringRate.rpt", RepNew.strFormula, "all", "", "", 0, "");
                frmrep4.Show();
        

            }
        }

        private void txtAssPartNo_DoubleClick(object sender, EventArgs e)
        {
            try
            { 
                    Callsearch("AssPartNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDeliveryInsp");
                    FrmV.Show(this);
                 
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtAssPartNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
               
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("AssPartNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDeliveryInsp");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                 
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmPreDeliveryInsp_Load(object sender, EventArgs e)
        {
            try
            {


                ////     Dtp1.Value = DateTime.Now;
                SW.SWGridColor(GrdPreDeliveryIns);
                SW.SWGridColor(GrdJobcard);
                SW.SWGridColor(GrdRej);
                SW.SWGridColor(GrdRework);
                SW.SWGridColor(GrdRecp1);

                SW.SWRowHeaderNo(GrdPreDeliveryIns);
                SW.SWRowHeaderNo(GrdJobcard);
                SW.SWRowHeaderNo(GrdRej);
                SW.SWRowHeaderNo(GrdRework);
                SW.SWRowHeaderNo(GrdRecp1);

                SW.SWRowHeaderNo(GrdSerialNo);
                SW.SWGridColor(GrdSerialNo);

                SW.SetFunctionalrights("Quality", "Pre Dispatch Inspection");


                if (TxtLocationCode.Text == "")
                {
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                }

                SW.SWFormButtonStatus(this, "");
                CodeGen();
                // FillGrid();

                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);

                }
                DataSet DS = new DataSet();
                DS = BL.Qualitysettingscreen("SelectDynamicPara", "");
                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    if (Convert.ToString(DS.Tables[0].Rows[0]["DynamicPara"]) == "1")
                    {

                        groupBox3.Visible = false;
                        PnlInspParameters.Visible = true;
                        PnlInspParameters.BringToFront();
                        BtnRpt.Visible = true;

                    }
                    else
                    {
                        PnlInspParameters.Visible = false;
                        BtnRpt.Visible = false;

                    }
                }
                else
                {
                    PnlInspParameters.Visible = false;
                    groupBox3.Visible = true;
                    BtnRpt.Visible = false;

                }

                DtData1 = new DataTable();
                DtData1.Columns.Add("InspNo", typeof(String));
                DtData1.Columns.Add("ReasonCode", typeof(String));
                DtData1.Columns.Add("ReasonName", typeof(String));
                DtData1.Columns.Add("Qty", typeof(double));
                DtData1.Columns.Add("Type", typeof(String));
                DtData1.Columns.Add("SINO", typeof(int));
                DtData1.Columns.Add("Jobcardno", typeof(String));


                DtData2 = new DataTable();
                DtData2.Columns.Add("InspNo", typeof(String));
                DtData2.Columns.Add("OPCode", typeof(String));
                DtData2.Columns.Add("OPName", typeof(String));
                DtData2.Columns.Add("ReasonCode", typeof(String));
                DtData2.Columns.Add("ReasonName", typeof(String));
                DtData2.Columns.Add("Qty", typeof(double));
                DtData2.Columns.Add("TobeProduceTo", typeof(String));
                DtData2.Columns.Add("SINO", typeof(int));
                DtData2.Columns.Add("AssPartNo", typeof(String));
                DtData2.Columns.Add("Jobcardno", typeof(String));




                DtData3 = new DataTable();
                DtData3.Columns.Add("InspNo", typeof(String));
                DtData3.Columns.Add("JobCardNo", typeof(String));
                DtData3.Columns.Add("JobCardQty", typeof(String));
                DtData3.Columns.Add("AcceptedQty", typeof(String));
                DtData3.Columns.Add("ConAcceptedQty", typeof(String));
                DtData3.Columns.Add("MfgLocation", typeof(String));
                DtData3.Columns.Add("BatchNo", typeof(String));
                DtData3.Columns.Add("StartNo", typeof(String));
                DtData3.Columns.Add("EndNo", typeof(String));
                DtData3.Columns.Add("SINO", typeof(int));
                DtData3.Columns.Add("RejQty", typeof(String));
                DtData3.Columns.Add("RwQty", typeof(String));



                DtData5 = new DataTable();
                DtData5.Columns.Add("InspNo", typeof(String));
                DtData5.Columns.Add("JobCardNo", typeof(String));
                DtData5.Columns.Add("MfgLocation", typeof(String));
                DtData5.Columns.Add("BatchNo", typeof(String));
                DtData5.Columns.Add("SerialNo", typeof(String));
                DtData5.Columns.Add("BSlNo", typeof(string));
                DtData5.Columns.Add("ItemCode", typeof(String));
                DtData5.Columns.Add("Accepted", typeof(int));
                DtData5.Columns.Add("SlNo", typeof(int));

                DtData6 = new DataTable();
                DtData6.Columns.Add("JobCardNo", typeof(String));
                DtData6.Columns.Add("MGrnno", typeof(String));
                DtData6.Columns.Add("Mitemcode", typeof(String));
                DtData6.Columns.Add("FGItemCode", typeof(String));
                DtData6.Columns.Add("QTY", typeof(String));
                DtData6.Columns.Add("GrnNo", typeof(string));
                DtData6.Columns.Add("itemcode", typeof(string));
                TxtInsBy.Text = MdlAuto.StrUserName;
                TxtLocationCode.Focus();


            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtFinalInspNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("FinalInspNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDeliveryInsp");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtFinalInspNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("FinalInspNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDeliveryInsp");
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

        private void txtFinalInspNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("FinalInspNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDeliveryInsp");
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

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }

      
    }
}
