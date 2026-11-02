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
using CrystalDecisions.CrystalReports.Engine;
using CrystalDecisions.Shared;
using CrystalDecisions.ReportSource;
using System.Reflection;
using System.Net;
using System.Net.Mail;
using System.Globalization;
using System.IO;
using System.Diagnostics;


namespace SWOT_MFG
{
    public partial class FrmContionalQtyApproval : Form
    {
        SWOTCommon SW = new SWOTCommon();
        SWOTCommonNew SW1 = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        int _intIncNo;
        DataTable Dt2;
        DataRow DRow2;
        DataRow DRow3;
        DataRow DRow4;
        DataRow DRowSl;
        DataTable LockDt = new DataTable();
        DataTable DtInsert = new DataTable();
        DataTable DtData1 = new DataTable();
        DataTable DtData3 = new DataTable();
        DataTable DtData4 = new DataTable();
        DataTable DtAllocate = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        DataTable DtAllocate3 = new DataTable();
        DataTable DtAllocate4 = new DataTable();
        DataTable DtAllocateSl = new DataTable();
        private ReportDocument RptOut;
        DataRow DRowRework;
        DataRow DRowAcpt;
        DataRow DRowCondAcpt;
        DataTable DTReworkData = new DataTable();
        DataTable DTAcptData = new DataTable();
        DataTable DTCondAcptData = new DataTable();
        DataTable DTReworkAllocate = new DataTable();
        DataTable DTAcptAllocate = new DataTable();
        DataTable DTCondAcptAllocate = new DataTable();
        DataTable dtSl = new DataTable();

        public FrmContionalQtyApproval()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            txtItem1.ForeColor = Color.Gray;
            txtItem1.Text = "Press F1 For Help";
            this.txtItem1.Leave += new System.EventHandler(this.txtItem1_Leave);
            this.txtItem1.Enter += new System.EventHandler(this.txtItem1_Enter);
            txtSupplier1.ForeColor = Color.Gray;
            txtSupplier1.Text = "Press F1 For Help";
            this.txtSupplier1.Leave += new System.EventHandler(this.txtSupplier1_Leave);
            this.txtSupplier1.Enter += new System.EventHandler(this.txtSupplier1_Enter);
            TxtInsp1.ForeColor = Color.Gray;
            TxtInsp1.Text = "Press F1 For Help";
            this.TxtInsp1.Leave += new System.EventHandler(this.TxtInsp1_Leave);
            this.TxtInsp1.Enter += new System.EventHandler(this.TxtInsp1_Enter);
            txtGrn1.ForeColor = Color.Gray;
            txtGrn1.Text = "Press F1 For Help";
            this.txtGrn1.Leave += new System.EventHandler(this.txtGrn1_Leave);
            this.txtGrn1.Enter += new System.EventHandler(this.txtGrn1_Enter);
            txtLocation1.ForeColor = Color.Gray;
            txtLocation1.Text = "Press F1 For Help";
            this.txtLocation1.Leave += new System.EventHandler(this.txtLocation1_Leave);
            this.txtLocation1.Enter += new System.EventHandler(this.txtLocation1_Enter);
           
          
        }

        private void FrmRecInsp_Load(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text == "")
                {
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                }
                CodeGen();
                SW.SWGridColor(GrdPndGRN);
            
                SW.SWGridColor(GrdRejReason);
                SW.SWGridColor(GrdRecp1);
                SW.SWGridColor(GrdAcceptReason);
                SW.SWGridColor(GrdCondReason);
                SW.SWGridColor(GrdReworkReason);
           
                SW.SWRowHeaderNo(GrdRejReason);
                SW.SWRowHeaderNo(GrdRecp1);
                SW.SWRowHeaderNo(GrdPndGRN);
                SW.SWRowHeaderNo(GrdAcceptReason);
                SW.SWRowHeaderNo(GrdCondReason);
                SW.SWRowHeaderNo(GrdReworkReason);
                SW.SetFunctionalrights("Quality", "Receiving Inspection");
                SW.SWFormButtonStatus(this, "");
                SW.SWRowHeaderNo(GrdGrnSlMain);
                SW.SWGridColor(GrdGrnSlMain);
                SW.SWFormColor(this);
                SW.SWLabelColor(this);
                SW1.DatePickerValidation(DTP1);
                TxtAppBy.Text = MdlAuto.StrUserName;
                digit();
                FillGrid1();
               // chkRetGrn.Enabled =true;

                SW1.AccyearValidation(TxtFrom, TxtTo, Dtp5, Dtp6);



                DtData1.Columns.Add(new DataColumn("AppNo", typeof(String)));
                DtData1.Columns.Add(new DataColumn("REASONCODE", typeof(String)));
                DtData1.Columns.Add(new DataColumn("QTY", typeof(String)));
                DtData1.Columns.Add(new DataColumn("SLNO", typeof(int)));
                DtData1.Columns.Add(new DataColumn("StockType", typeof(String)));


                DTReworkData.Columns.Add(new DataColumn("ReworkAppNo", typeof(String)));
                DTReworkData.Columns.Add(new DataColumn("ReworkREASONCODE", typeof(String)));
                DTReworkData.Columns.Add(new DataColumn("ReworkQTY", typeof(String)));
                DTReworkData.Columns.Add(new DataColumn("ReworkSLNO", typeof(int)));
                label17.Visible = true;
                label36.Visible = false;
        


            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void FrmRecInsp_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar == 13)
                {
                    SW.SWFormKeyPress(this, e.KeyChar);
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

        protected void CodeGen()
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (TxtLocationCode.Text != "")
                    {
                        _intIncNo = SW.SWGetMaxCode1("TBL_ConAccQtyApprovalHD", "IncNo", "LocationCode", TxtLocationCode.Text, "AccYear", SWOT_MFG.MdlAuto.StrAccYear);
                        TxtInspNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                        TxtInspDate.Text = (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy"));
                        if (SW.SWValidateDate(Convert.ToDateTime(TxtInspDate.Text).ToString("MM/dd/yyyy")) == false)
                        {
                            TxtInspDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                        }

                        TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                        //chkRetGrn.Enabled = true;
                    }
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }


        protected void CodeGenNew()
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (TxtLocationCode.Text != "")
                    {
                        _intIncNo = SW.SWGetMaxCode1("TBL_ConAccQtyApprovalHD", "IncNo", "LocationCode", TxtLocationCode.Text, "AccYear", SWOT_MFG.MdlAuto.StrAccYear);
                        TxtInspNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));

                    }
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void digit()
        {
            try
            {
                if (TxtRejQty.Text == "") TxtRejQty.Text = "0";
                if (TxtInspQty.Text == "") TxtInspQty.Text = "0";
                if (TxtAccQty.Text == "") TxtAccQty.Text = "0";
               
                if (TxtPendingGrn.Text == "") TxtPendingGrn.Text = "0";
                if (TxtReworkQty.Text == "") TxtReworkQty.Text = "0";
                if (TxtReturnParty.Text == "") TxtReturnParty.Text = "0";
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void InsertTable(String Flagtype)
        {
            try
            {
                if (StrAction == "Save")
                {
                    CodeGenNew();
                }
                String com = TxtLocationCode.Text + TxtInspNo.Text + '/' + TxtAccYear.Text;
                //DataRow DRow = null;
                //DtAllocate.Rows.Clear();
               
                DtAllocate1 = DtData1;
                DTReworkAllocate = DTReworkData;




                DtInsert = BL.ConditionalAccQtyapp(Flagtype, com.ToString(), TxtInspDate.Text, TxtAccYear.Text,
                TxtInspNo.Text, TxtSuppCode.Text, TxtGrnNo.Text, TxtGrnDate.Text,
                TxtGroupCode.Text, TxtItemCode.Text, TxtUom.Text,
                TxtGRNQty.Text,  TxtRejQty.Text, TxtAppBy.Text, TxtCertNo.Text,
                TxtCertDate.Text, TxtRemarks.Text,
                SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),
                TxtLocationCode.Text,TxtInspQty.Text, TxtAccQty.Text,
                TxtReturnParty.Text, TxtReworkQty.Text, TxtPendingGrn.Text, TxtPartyType.Text,txtinspNoNew.Text, DTReworkAllocate,DtAllocate1,txtinspDtnew.Text);

                ErrorResult = BL.checkErrorinDatatable(DtInsert);
                if (ErrorResult == "No Error" || ErrorResult == "No Records")
                {
                    MessageBox.Show("Approve No" + " " + Convert.ToString(TxtInspNo.Text) + " " + "" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                    //if (MessageBox.Show("Do you want to Continue Send Mail?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    //{
                    //    if (TxtEmail.Text != "")
                    //    {
                    //        LoadReport();
                    //    }
                    //    else
                    //    {
                    //        MessageBox.Show("Supplier" + " " + TxtSuppName.Text + " " + " Has No Mail Id", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                    //    }

                    //}
                  //  SW.SetFunctionalrights("Quality", "Receiving Inspection");
                    SW.SWFormButtonStatus(this, StrAction);
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    TxtInspNo.ReadOnly = true;
                    DTReworkData.Rows.Clear();

                    GrdRejReason.Rows.Clear();
                    DtData1.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    TxtAccQty.ReadOnly = false;
                   // TxtCondAcptQty.ReadOnly = false;
                    digit();
                    //chkRetGrn.Checked = false;
                   /// FillGrid();
                    CodeGen();
                    TxtAppBy.Text = MdlAuto.StrUserName;
                    DTP1.Value = DateTime.Now;
                    TxtLocationCode.Focus();
                    DTReworkData.Clear();
                    TxtReworkQty.Clear();
                    SW.SWCntrlsClear(this);
                    TxtReworkQty.Clear();
                    TxtReturnParty.Clear();
                }
                else
                {
                    MessageBox.Show("Error Result :" + ErrorResult.ToString());
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "REASON":
                        SW.SWComSearch("select ReasonCode,ReasonName from TBL_REASON", "REASON", "ReasonCode", "ReasonName", this, "", "Reason Code", "Reason Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "ReworkREASON":
                        SW.SWComSearch("select ReasonCode,ReasonName from TBL_REASON", "ReworkREASON", "ReasonCode", "ReasonName", this, "", "Reason Code", "Reason Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "CondAcptREASON":
                        SW.SWComSearch("select ReasonCode,ReasonName from TBL_REASON", "CondAcptREASON", "ReasonCode", "ReasonName", this, "", "Reason Code", "Reason Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;


                    case "INSPBY":
                        SW.SWComSearch("select Distinct EmployeeCode,EmployeeName from TBL_EmployeeMaster", "INSPBY", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "APPBY":

                        SW.SWComSearch("select Distinct EmployeeCode,EmployeeName  from TBL_EmployeeMaster", "APPBY", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "ITEM":


                        SW.SWComSearch(" select distinct a.GrnNo,a.GRNDt,a.inspNo,c.SubGroup,c.ItemName,a.pndqty,a.grnqty from ViewConAccQtyApproval a ,Tbl_VendorHd b,ViwItemAllDetails c   where  a.PartyCode=b.partyCode and a.itemcode=c.ItemCode   and  a.LocationCode='" + TxtLocationCode.Text + "' and  a.PartyCode='" + TxtSuppCode.Text + "' ", "ITEM", "a.GrnNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "a.SubGroup", "Group Code", "a.InspNo", "Inspection No", "a.ItemName", "Item Name", "b.grnqty", "Conditional Acc Qty", "a.pndqty", "Pending Qty", "", 0, "");
                      
                  
                      break;

                    

                    case "Location":
                        //SW.SWComSearch("select distinct LocationCode,LocationName from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        String StrSql = "SELECT distinct A.LocationCode , B.LocationName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '" + MdlAuto.StrUserName + "'";
                        SW.SWComSearch(StrSql, "Location", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        
                        break;

                    case "selectGroup":
                    if (TxtsItemName.Text == "")
                        {
                            SW.SWComSearch("select distinct b.MainGroup,c.MainGroupName  from ViewConAccQtyApproval a,ViwItemDetails b,Tbl_MainGroup c where a.LocationCode='" + TxtLocationCode.Text + "' and a.ItemCode=b.ItemCode and b.MainGroup=c.MainGroupCode ", "selectGroup", "b.MainGroup", "c.MainGroupName", this, "where", "Group Code", "Group Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("select distinct b.MainGroup,c.MainGroupName  from ViewConAccQtyApproval a,ViwItemDetails b,Tbl_MainGroup c where a.LocationCode='" + TxtLocationCode.Text + "' and a.ItemCode ='" + TxtSItemCode.Text + "' and a.ItemCode=b.ItemCode and b.MainGroup=c.MainGroupCode ", "selectGroup", "b.MainGroup", "c.MainGroupName", this, "where", "Group Code", "Group Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                       
                        break;

                      case "selectItem":
                  
                     if (TxtGrpName.Text == "")
                            {
                                SW.SWComSearch("select distinct a.ItemCode,b.ItemName  from ViewConAccQtyApproval a,ViwItemDetails b where a.ItemCode=b.ItemCode  and LocationCode='" + TxtLocationCode.Text + "'", "selectItem", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else
                            {
                                SW.SWComSearch("select distinct a.ItemCode,b.ItemName  from ViewConAccQtyApproval a,ViwItemDetails b,Tbl_MainGroup c where a.LocationCode='" + TxtLocationCode.Text + "' and b.MainGroup ='" + TxtGrpCode.Text + "' and a.ItemCode=b.ItemCode ", "selectItem", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        
                       break;

                    case "INSPNO":
                        if ((txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("  select  a.ConAppNo,a.AppDt,a.PartyCode,B.PartyName,A.GRNNo,A.ItemCode,C.ItemName  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c  where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode   and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.ConAppNo", "a.AppDt", this, "where", "Approve No", "Approve Date", "Desc", "a.PartyCode", "Party Code", "b.PartyName", "Party Name", "a.GRNNo", "GRN No", "a.ItemCode", "Item Code", "c.ItemName", "Item Name", "", 0, "");

                        }
                        if ((txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select  a.ConAppNo,a.AppDt,a.PartyCode,B.PartyName,A.GRNNo,A.ItemCode,C.ItemName  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode  and c.ItemName='" + txtItem1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.ConAppNo", "a.AppDt", this, "where", "Approve No", "Approve Date", "Desc", "a.PartyCode", "Party Code", "b.PartyName", "Party Name", "a.GRNNo", "GRN No", "a.ItemCode", "Item Code", "c.ItemName", "Item Name", "", 0, "");
                        }
                        if ((txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select  a.ConAppNo,a.AppDt,a.PartyCode,B.PartyName,A.GRNNo,A.ItemCode,C.ItemName  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode  and b.PartyName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.ConAppNo", "a.AppDt", this, "where", "Approve No", "Approve Date", "Desc", "a.PartyCode", "Party Code", "b.PartyName", "Party Name", "a.GRNNo", "GRN No", "a.ItemCode", "Item Code", "c.ItemName", "Item Name", "", 0, "");
                        }
                        if ((txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select  a.ConAppNo,a.AppDt,a.PartyCode,B.PartyName,A.GRNNo,A.ItemCode,C.ItemName  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.ConAppNo", "a.AppDt", this, "where", "Approve No", "Approve Date", "Desc", "a.PartyCode", "Party Code", "b.PartyName", "Party Name", "a.GRNNo", "GRN No", "a.ItemCode", "Item Code", "c.ItemName", "Item Name", "", 0, "");
                        }
                        if ((txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select  a.ConAppNo,a.AppDt,a.PartyCode,B.PartyName,A.GRNNo,A.ItemCode,C.ItemName  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and A.LocationCode='" + txtLocation1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.ConAppNo", "a.AppDt", this, "where", "Approve No", "Approve Date", "Desc", "a.PartyCode", "Party Code", "b.PartyName", "Party Name", "a.GRNNo", "GRN No", "a.ItemCode", "Item Code", "c.ItemName", "Item Name", "", 0, "");
                        }


                        if ((txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select  a.ConAppNo,a.AppDt,a.PartyCode,B.PartyName,A.GRNNo,A.ItemCode,C.ItemName  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and  c.ItemName='" + txtItem1.Text + "' and b.PartyName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.ConAppNo", "a.AppDt", this, "where", "Approve No", "Approve Date", "Desc", "a.PartyCode", "Party Code", "b.PartyName", "Party Name", "a.GRNNo", "GRN No", "a.ItemCode", "Item Code", "c.ItemName", "Item Name", "", 0, "");
                        }

                        if ((txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select  a.ConAppNo,a.AppDt,a.PartyCode,B.PartyName,A.GRNNo,A.ItemCode,C.ItemName  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and  c.ItemName='" + txtItem1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.ConAppNo", "a.AppDt", this, "where", "Approve No", "Approve Date", "Desc", "a.PartyCode", "Party Code", "b.PartyName", "Party Name", "a.GRNNo", "GRN No", "a.ItemCode", "Item Code", "c.ItemName", "Item Name", "", 0, "");
                        }
                        if ((txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select  a.ConAppNo,a.AppDt,a.PartyCode,B.PartyName,A.GRNNo,A.ItemCode,C.ItemName  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and  c.ItemName='" + txtItem1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.ConAppNo", "a.AppDt", this, "where", "Approve No", "Approve Date", "Desc", "a.PartyCode", "Party Code", "b.PartyName", "Party Name", "a.GRNNo", "GRN No", "a.ItemCode", "Item Code", "c.ItemName", "Item Name", "", 0, "");
                        }

                        if ((txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select  a.ConAppNo,a.AppDt,a.PartyCode,B.PartyName,A.GRNNo,A.ItemCode,C.ItemName  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and  b.PartyName='" + txtSupplier1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.ConAppNo", "a.AppDt", this, "where", "Approve No", "Approve Date", "Desc", "a.PartyCode", "Party Code", "b.PartyName", "Party Name", "a.GRNNo", "GRN No", "a.ItemCode", "Item Code", "c.ItemName", "Item Name", "", 0, "");
                        }
                        if ((txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select  a.ConAppNo,a.AppDt,a.PartyCode,B.PartyName,A.GRNNo,A.ItemCode,C.ItemName  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and  b.PartyName='" + txtSupplier1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.ConAppNo", "a.AppDt", this, "where", "Approve No", "Approve Date", "Desc", "a.PartyCode", "Party Code", "b.PartyName", "Party Name", "a.GRNNo", "GRN No", "a.ItemCode", "Item Code", "c.ItemName", "Item Name", "", 0, "");
                        }
                        if ((txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select  a.ConAppNo,a.AppDt,a.PartyCode,B.PartyName,A.GRNNo,A.ItemCode,C.ItemName  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and  a.LocationCode='" + txtLocation1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.ConAppNo", "a.AppDt", this, "where", "Approve No", "Approve Date", "Desc", "a.PartyCode", "Party Code", "b.PartyName", "Party Name", "a.GRNNo", "GRN No", "a.ItemCode", "Item Code", "c.ItemName", "Item Name", "", 0, "");
                        }



                        if ((txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select  a.ConAppNo,a.AppDt,a.PartyCode,B.PartyName,A.GRNNo,A.ItemCode,C.ItemName  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and  c.ItemName='" + txtItem1.Text + "'  and  b.PartyName='" + txtSupplier1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.ConAppNo", "a.AppDt", this, "where", "Approve No", "Approve Date", "Desc", "a.PartyCode", "Party Code", "b.PartyName", "Party Name", "a.GRNNo", "GRN No", "a.ItemCode", "Item Code", "c.ItemName", "Item Name", "", 0, "");
                        }

                        if ((txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select  a.ConAppNo,a.AppDt,a.PartyCode,B.PartyName,A.GRNNo,A.ItemCode,C.ItemName  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and  c.ItemName='" + txtItem1.Text + "'  and  b.PartyName='" + txtSupplier1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.ConAppNo", "a.AppDt", this, "where", "Approve No", "Approve Date", "Desc", "a.PartyCode", "Party Code", "b.PartyName", "Party Name", "a.GRNNo", "GRN No", "a.ItemCode", "Item Code", "c.ItemName", "Item Name", "", 0, "");
                        }


                        if ((txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select  a.ConAppNo,a.AppDt,a.PartyCode,B.PartyName,A.GRNNo,A.ItemCode,C.ItemName  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and  c.ItemName='" + txtItem1.Text + "'  and  a.LocationCode='" + txtLocation1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.ConAppNo", "a.AppDt", this, "where", "Approve No", "Approve Date", "Desc", "a.PartyCode", "Party Code", "b.PartyName", "Party Name", "a.GRNNo", "GRN No", "a.ItemCode", "Item Code", "c.ItemName", "Item Name", "", 0, "");
                        }

                        if ((txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select  a.ConAppNo,a.AppDt,a.PartyCode,B.PartyName,A.GRNNo,A.ItemCode,C.ItemName  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and  a.LocationCode='" + txtLocation1.Text + "'  and  b.PartyName='" + txtSupplier1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.ConAppNo", "a.AppDt", this, "where", "Approve No", "Approve Date", "Desc", "a.PartyCode", "Party Code", "b.PartyName", "Party Name", "a.GRNNo", "GRN No", "a.ItemCode", "Item Code", "c.ItemName", "Item Name", "", 0, "");
                        }
                        if ((txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select  a.ConAppNo,a.AppDt,a.PartyCode,B.PartyName,A.GRNNo,A.ItemCode,C.ItemName  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and  c.ItemName='" + txtItem1.Text + "'and  a.LocationCode='" + txtLocation1.Text + "'  and  b.PartyName='" + txtSupplier1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.ConAppNo", "a.AppDt", this, "where", "Approve No", "Approve Date", "Desc", "a.PartyCode", "Party Code", "b.PartyName", "Party Name", "a.GRNNo", "GRN No", "a.ItemCode", "Item Code", "c.ItemName", "Item Name", "", 0, "");
                        }


                        break;



                    case "Item1":

                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select  A.ItemCode,C.ItemName  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ItemCode", "c.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", " ", "", " ", "", "", "", " ", "", " ", "", 0, "");

                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select distinct A.ItemCode,C.ItemName  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and a.ConAppNo='" + TxtInsp1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ItemCode", "c.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", " ", "", " ", "", "", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select distinct A.ItemCode,C.ItemName  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and b.PartyName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ItemCode", "c.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select distinct A.ItemCode,C.ItemName  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ItemCode", "c.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select distinct A.ItemCode,C.ItemName  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ItemCode", "c.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }



                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select distinct A.ItemCode,C.ItemName  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and a.ConAppNo='" + TxtInsp1.Text + "' and b.PartyName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ItemCode", "c.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }

                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select distinct A.ItemCode,C.ItemName  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and a.ConAppNo='" + TxtInsp1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ItemCode", "c.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select distinct A.ItemCode,C.ItemName  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and a.ConAppNo='" + TxtInsp1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ItemCode", "c.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }

                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select distinct A.ItemCode,C.ItemName  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and  b.PartyName='" + txtSupplier1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ItemCode", "c.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text!= "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select distinct A.ItemCode,C.ItemName  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and  b.PartyName='" + txtSupplier1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ItemCode", "c.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select distinct A.ItemCode,C.ItemName  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and  a.GRNNo='" + txtGrn1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ItemCode", "c.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }


                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select distinct A.ItemCode,C.ItemName  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and a.ConAppNo='" + TxtInsp1.Text + "'  and  b.PartyName='" + txtSupplier1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ItemCode", "c.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select distinct A.ItemCode,C.ItemName  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and a.ConAppNo='" + TxtInsp1.Text + "'  and  b.PartyName='" + txtSupplier1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ItemCode", "c.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select distinct A.ItemCode,C.ItemName  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and a.ConAppNo='" + TxtInsp1.Text + "'  and  a.GRNNo='" + txtGrn1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ItemCode", "c.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select distinct A.ItemCode,C.ItemName  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and  b.PartyName='" + txtSupplier1.Text + "'  and  a.GRNNo='" + txtGrn1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ItemCode", "c.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select distinct A.ItemCode,C.ItemName  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and a.ConAppNo='" + TxtInsp1.Text + "' and  b.PartyName='" + txtSupplier1.Text + "'  and  a.GRNNo='" + txtGrn1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ItemCode", "c.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        break;

                    case "Supplier1":

                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select  a.PartyCode,b.PartyName  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.PartyCode", "b.PartyName", this, "where", "Party Code", "Party Name", "Desc", "", " ", "", " ", "", "", "", " ", "", " ", "", 0, "");

                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select  a.PartyCode,b.PartyName   from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and a.ConAppNo='" + TxtInsp1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.PartyCode", "b.PartyName", this, "where", "Party Code", "Party Name", "Desc", "", " ", "", " ", "", "", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select  a.PartyCode,b.PartyName   from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and c.ItemName='" + txtItem1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.PartyCode", "b.PartyName", this, "where", "Party Code", "Party Name", "Desc", "", "", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select  a.PartyCode,b.PartyName   from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.PartyCode", "b.PartyName", this, "where", "Party Code", "Party Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select  a.PartyCode,b.PartyName   from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.PartyCode", "b.PartyName", this, "where", "Party Code", "Party Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }


                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select  a.PartyCode,b.PartyName   from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and a.ConAppNo='" + TxtInsp1.Text + "' and c.ItemName='" + txtItem1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.PartyCode", "b.PartyName", this, "where", "Party Code", "Party Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }

                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select  a.PartyCode,b.PartyName   from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and a.ConAppNo='" + TxtInsp1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.PartyCode", "b.PartyName", this, "where", "Party Code", "Party Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select  a.PartyCode,b.PartyName   from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and a.ConAppNo='" + TxtInsp1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.PartyCode", "b.PartyName", this, "where", "Party Code", "Party Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }


                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select  a.PartyCode,b.PartyName   from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and  b.ItemName='" + txtItem1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.PartyCode", "b.PartyName", this, "where", "Party Code", "Party Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select  a.PartyCode,b.PartyName  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and  b.ItemName='" + txtItem1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.PartyCode", "b.PartyName", this, "where", "Party Code", "Party Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select  a.PartyCode,b.PartyName   from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and  a.GRNNo='" + txtGrn1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.PartyCode", "b.PartyName", this, "where", "Party Code", "Party Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }


                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select  a.PartyCode,b.PartyName   from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and a.ConAppNo='" + TxtInsp1.Text + "'  and  c.ItemName='" + txtItem1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.PartyCode", "b.PartyName", this, "where", "Party Code", "Party Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }

                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select  a.PartyCode,b.PartyName   from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and a.ConAppNo='" + TxtInsp1.Text + "'  and  c.ItemName='" + txtItem1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.PartyCode", "b.PartyName", this, "where", "Party Code", "Party Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select  a.PartyCode,b.PartyName   from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and a.ConAppNo='" + TxtInsp1.Text + "'  and  a.LocationCode='" + txtLocation1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.PartyCode", "b.PartyName", this, "where", "Party Code", "Party Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select  a.PartyCode,b.PartyName   from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and  a.LocationCode='" + txtLocation1.Text + "'  and  c.ItemName='" + txtItem1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.PartyCode", "b.PartyName", this, "where", "Party Code", "Party Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select  a.PartyCode,b.PartyName   from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and a.ConAppNo='" + TxtInsp1.Text + "'and  a.LocationCode='" + txtLocation1.Text + "'  and  c.ItemName='" + txtItem1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.SuppCode", "b.PartyName", this, "where", "Party Code", "Party Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        break;




                    case "Grn1":

                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select A.GRNNo,a.GRNDt from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", " ", "", " ", "", "", "", " ", "", " ", "", 0, "");

                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select A.GRNNo,a.GRNDt from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and a.ConAppNo='" + TxtInsp1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", " ", "", " ", "", "", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select  A.GRNNo,a.GRNDt  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and b.ItemName='" + txtItem1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", "", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            //SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from TBL_SUPPINSPHD a ,ViwItemDetails b,Tbl_VendorHd c where a.ItemCode=b.ItemCode and a.SuppCode=c.PartyCode and c.PartyName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No ", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                            SW.SWComSearch(" select  A.GRNNo,a.GRNDt  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and  c.PartyName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            //SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from TBL_SUPPINSPHD a ,ViwItemDetails b,Tbl_VendorHd c where a.ItemCode=b.ItemCode and a.SuppCode=c.PartyCode and c.PartyName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No ", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                            SW.SWComSearch(" select  A.GRNNo,a.GRNDt  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and  a.LocationCode='" + txtLocation1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }

                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select  A.GRNNo,a.GRNDt  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and a.ConAppNo='" + TxtInsp1.Text + "' and c.ItemName='" + txtItem1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }

                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select  A.GRNNo,a.GRNDt  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and a.ConAppNo='" + TxtInsp1.Text + "' and b.PartyName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select A.GRNNo,a.GRNDt  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and a.ConAppNo='" + TxtInsp1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select  A.GRNNo,a.GRNDt  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and  c.ItemName='" + txtItem1.Text + "' and b.PartyName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select  A.GRNNo,a.GRNDt  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and  c.ItemName='" + txtItem1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select  A.GRNNo,a.GRNDt  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and  a.LocationCode='" + txtLocation1.Text + "' and b.PartyName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        

                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select A.GRNNo,a.GRNDt  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and a.ConAppNo='" + TxtInsp1.Text + "'  and  c.ItemName='" + txtItem1.Text + "' and b.PartyName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select A.GRNNo,a.GRNDt  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and a.ConAppNo='" + TxtInsp1.Text + "'  and  c.ItemName='" + txtItem1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select A.GRNNo,a.GRNDt  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and a.ConAppNo='" + TxtInsp1.Text + "'  and  a.LocationCode='" + txtLocation1.Text + "' and b.PartyName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select  A.GRNNo,a.GRNDt  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and  a.LocationCode='" + txtLocation1.Text + "'  and  c.ItemName='" + txtItem1.Text + "' and b.PartyName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select  A.GRNNo,a.GRNDt  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and a.ConAppNo='" + TxtInsp1.Text + "' and  a.LocationCode='" + txtLocation1.Text + "'  and  c.ItemName='" + txtItem1.Text + "' and b.PartyName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        break;
                    case "Location1":

                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select  a.LocationCode,d.LocationName  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c,Tbl_Location d where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and a.locationCode=d.locationCode  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "d.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", " ", "", " ", "", "", "", " ", "", " ", "", 0, "");

                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select  a.LocationCode,d.LocationName  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c,Tbl_Location d where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and a.locationCode=d.locationCode and a.ConAppNo='" + TxtInsp1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "d.LocationName", this, "where", "Location code", "Location Name", "Desc", "", " ", "", " ", "", "", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select  a.LocationCode,d.LocationName  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c,Tbl_Location d where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and a.locationCode=d.locationCode and c.ItemName='" + txtItem1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "d.LocationName", this, "where", "Location code", "Location Name", "Desc", "", "", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help"))
                        {
                            //SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from TBL_SUPPINSPHD a ,ViwItemDetails b,Tbl_VendorHd c where a.ItemCode=b.ItemCode and a.SuppCode=c.PartyCode and c.PartyName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No ", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                            SW.SWComSearch("select  a.LocationCode,d.LocationName  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c,Tbl_Location d where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and a.locationCode=d.locationCode and  b.PartyName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "d.LocationName", this, "where", "Location code", "Location Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help"))
                        {
                            //SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from TBL_SUPPINSPHD a ,ViwItemDetails b,Tbl_VendorHd c where a.ItemCode=b.ItemCode and a.SuppCode=c.PartyCode and c.PartyName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No ", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                            SW.SWComSearch(" select  a.LocationCode,d.LocationName  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c,Tbl_Location d where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and a.locationCode=d.locationCode and  a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "d.LocationName", this, "where", "Location code", "Location Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }

                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select  a.LocationCode,d.LocationName  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c,Tbl_Location d where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and a.locationCode=d.locationCode and a.ConAppNo='" + TxtInsp1.Text + "' and c.ItemName='" + txtItem1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "d.LocationName", this, "where", "Location code", "Location Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }

                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select  a.LocationCode,d.LocationName  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c,Tbl_Location d where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and a.locationCode=d.locationCode and a.ConAppNo='" + TxtInsp1.Text + "' and b.PartyName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "d.LocationName", this, "where", "Location code", "Location Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select  a.LocationCode,d.LocationName  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c,Tbl_Location d where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and a.locationCode=d.locationCode and a.ConAppNo='" + TxtInsp1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "d.LocationName", this, "where", "Location code", "Location Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select  a.LocationCode,d.LocationName  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c,Tbl_Location d where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and a.locationCode=d.locationCode and  c.ItemName='" + txtItem1.Text + "' and b.PartyName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "d.LocationName", "d.LocationName", this, "where", "Location code", "Location Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select  a.LocationCode,d.LocationName  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c,Tbl_Location d where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and a.locationCode=d.locationCode and  c.ItemName='" + txtItem1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "d.LocationName", this, "where", "Location code", "Location Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select  a.LocationCode,d.LocationName  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c,Tbl_Location d where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and a.locationCode=d.locationCode and  a.GRNNo='" + txtGrn1.Text + "' and b.PartyName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "d.LocationName", this, "where", "Location code", "Location Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }


                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select  a.LocationCode,d.LocationName  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c,Tbl_Location d where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and a.locationCode=d.locationCode and a.ConAppNo='" + TxtInsp1.Text + "'  and  c.ItemName='" + txtItem1.Text + "' and b.PartyName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "d.LocationName", this, "where", "Location code", "Location Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select  a.LocationCode,d.LocationName  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c,Tbl_Location d where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and a.locationCode=d.locationCode and a.ConAppNo='" + TxtInsp1.Text + "'  and  c.ItemName='" + txtItem1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "d.LocationName", this, "where", "Location code", "Location Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch(" select  a.LocationCode,d.LocationName  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c,Tbl_Location d where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and a.locationCode=d.locationCode and a.ConAppNo='" + TxtInsp1.Text + "'  and  a.GRNNo='" + txtGrn1.Text + "' and b.PartyName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "d.LocationName", this, "where", "Location code", "Location Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select  a.LocationCode,d.LocationName  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c,Tbl_Location d where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and a.locationCode=d.locationCode and  a.GRNNo='" + txtGrn1.Text + "'  and  c.ItemName='" + txtItem1.Text + "' and b.PartyName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "d.LocationName", this, "where", "Location code", "Location Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select  a.LocationCode,d.LocationName  from TBL_ConAccQtyApprovalHD A,Tbl_VendorHd B,ViwItemDetails c,Tbl_Location d where A.PartyCode = B.PartyCode and A.ItemCode=c.ItemCode and a.locationCode=d.locationCode and a.ConAppNo='" + TxtInsp1.Text + "' and  a.GRNNo='" + txtGrn1.Text + "'  and  c.ItemName='" + txtItem1.Text + "' and b.PartyName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.AppDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "d.LocationName", this, "where", "Location code", "Location Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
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
                    case "REASON":
                        int RowCount;
                        if (SW.SWGridCheckReaptedTwo(GrdRejReason, FrmView.listvar, FrmView.ListSubVar, 0, 1))
                        {
                            GrdRejReason.Rows.Add();
                            RowCount = GrdRejReason.RowCount;
                            GrdRejReason.Rows[RowCount - 2].Cells[0].Value = FrmView.listvar;
                            GrdRejReason.Rows[RowCount - 2].Cells[1].Value = FrmView.ListSubVar;
                            GrdRejReason.Rows[RowCount - 2].Cells[2].Selected = true;
                            GrdRejReason.CurrentCell = GrdRejReason.Rows[RowCount - 2].Cells[2];
                        }
                        else
                        {
                            MessageBox.Show("This Reason Code Already Exist", SW.strCompanyName);
                        }
                        break;

                    case "ReworkREASON":
                        int RowCount1;
                        if (SW.SWGridCheckReaptedTwo(GrdReworkReason, FrmView.listvar, FrmView.ListSubVar, 0, 1))
                        {
                            GrdReworkReason.Rows.Add();
                            RowCount1 = GrdReworkReason.RowCount;
                            GrdReworkReason.Rows[RowCount1 - 2].Cells[0].Value = FrmView.listvar;
                            GrdReworkReason.Rows[RowCount1 - 2].Cells[1].Value = FrmView.ListSubVar;
                            GrdReworkReason.Rows[RowCount1 - 2].Cells[2].Selected = true;
                            GrdReworkReason.CurrentCell = GrdReworkReason.Rows[RowCount1 - 2].Cells[2];
                        }
                        else
                        {
                            MessageBox.Show("This Reason Code Already Exist", SW.strCompanyName);
                        }
                        break;

                    case "CondAcptREASON":
                        int RowCount2;
                        if (SW.SWGridCheckReaptedTwo(GrdCondReason, FrmView.listvar, FrmView.ListSubVar, 0, 1))
                        {
                            GrdCondReason.Rows.Add();
                            RowCount2 = GrdCondReason.RowCount;
                            GrdCondReason.Rows[RowCount2 - 2].Cells[0].Value = FrmView.listvar;
                            GrdCondReason.Rows[RowCount2 - 2].Cells[1].Value = FrmView.ListSubVar;
                            GrdCondReason.Rows[RowCount2 - 2].Cells[2].Selected = true;
                            GrdCondReason.CurrentCell = GrdCondReason.Rows[RowCount2 - 2].Cells[2];
                        }
                        else
                        {
                            MessageBox.Show("This Reason Code Already Exist", SW.strCompanyName);
                        }
                        break;


                  

                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        //chkRetGrn.Checked = false;
                        TxtSuppCode.Focus();
                        break;

                    case "APPBY":
                        TxtAppBy.Text = FrmView.ListSubVar;
                        TxtCertNo.Focus();
                        break;

                    case "INSPNO":
                        TxtInsp1.Text = Convert.ToString(FrmView.listvar);
                        break;
                    case "Supplier1":
                        txtSupplier1.Text = FrmView.ListSubVar;
                        break;
                    case "Grn1":
                        txtGrn1.Text = FrmView.listvar;
                        break;
                    case "Location1":
                        txtLocation1.Text = FrmView.listvar;
                        break;
                    case "Item1":
                        txtItem1.Text = FrmView.ListSubVar;
                        break;

                    case "SUPPLIER":
                        TxtSuppCode.Text = FrmView.listvar;
                        TxtSuppName.Text = FrmView.ListSubVar;
                        TxtGrnNo.Focus();
                        TxtGrnNo.Text = "";
                        TxtGrnDate.Text = "";
                        TxtGroupCode.Text = "";
                        TxtGroupName.Text = "";
                        TxtItemCode.Text = "";
                        TxtItemName.Text = "";
                        TxtGRNQty.Text = "0";
                        TxtPendingGrn.Text = "0";
                        TxtUom.Text = "";
                        TxtInspQty.Text = "0";
                        TxtRejQty.Text = "0";
                       
                        digit();
                        break;

                     



                    case "selectGroup":
                        TxtGrpCode.Text = FrmView.listvar;
                        TxtGrpName.Text = FrmView.ListSubVar;
                        
                        break;



                    case "selectItem":
                        TxtSItemCode.Text = FrmView.listvar;
                        TxtsItemName.Text = FrmView.ListSubVar;
                        
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

      

        public void DisplayHeaderTable(String Type, String INSPNO)
        {
            try
            {
                DataTable ds = new DataTable();
                ds = BL.GetConAccQtyAppDelete(Type, INSPNO, "", "", "", "", "", "", "", "", "");
                int row = ds.Rows.Count;
                if (row > 0)
                {


                    TxtSuppCode.Text = ds.Rows[0]["PartyCode"].ToString();
                    TxtSuppName.Text = SW.SWGet_Name("PartyName", "Tbl_VendorHd", "PartyCode", TxtSuppCode.Text);
                    TxtGrnNo.Text = ds.Rows[0]["GRNNo"].ToString();

                    TxtPartyType.Text = ds.Rows[0]["PartyType"].ToString();
                    if (TxtPartyType.Text == "Supplier")
                    {
                        label17.Visible = true;
                        label36.Visible = false;
                    }
                    else
                    {
                        label17.Visible = false;
                        label36.Visible = true;
                    }

                    string Entrydate = "";
                    if (TxtPartyType.Text == "Supplier")
                    {
                     Entrydate = SW.SWGet_Name("EntryDate", "Tbl_SupGrnHd", "GrnNo", TxtGrnNo.Text);
                    }
                    else
                    {
                       Entrydate = SW.SWGet_Name("EntryDate", "Tbl_SCInspHD", "GRNNo", TxtGrnNo.Text);
                    }

                  
                    string Time = Convert.ToDateTime(Entrydate).ToString("hh:mm tt");
                    if (Time == "12:00 AM")
                    {
                        TxtGrnTime.Text = "";
                    }
                    else
                    {
                        TxtGrnTime.Text = Time;
                    }


                    if (Convert.ToString(ds.Rows[0]["GRNDt"]) == "")
                    {
                        TxtGrnDate.Text = "";
                    }
                    else
                    {
                        TxtGrnDate.Text = Convert.ToDateTime(ds.Rows[0]["GRNDt"]).ToString("dd/MM/yyyy");

                    }
                 
                    TxtGroupCode.Text = ds.Rows[0]["GroupCode"].ToString();
                    TxtGroupName.Text = SW.SWGet_Name("SubGroupName", "Tbl_ItemSubGroup", "SubGroupCode", TxtGroupCode.Text);
                    TxtItemCode.Text = ds.Rows[0]["ItemCode"].ToString();
                    TxtItemName.Text = SW.SWGet_Name("ItemName", "ViwItemDetails", "ItemCode", TxtItemCode.Text);
                    TxtGRNQty.Text = ds.Rows[0]["TotalConaccQty"].ToString();
                    TxtUom.Text = ds.Rows[0]["UOM"].ToString();
                    TxtInspQty.Text = ds.Rows[0]["ConditionalAccQty"].ToString();
                    TxtRejQty.Text = ds.Rows[0]["RejQty"].ToString();
                    TxtRemarks.Text = ds.Rows[0]["Remarks"].ToString();
                    TxtAppBy.Text = ds.Rows[0]["AppBy"].ToString();
                  //  TxtInspBy.Text = ds.Rows[0]["InspBy"].ToString();
                    TxtCertNo.Text = ds.Rows[0]["CertNo"].ToString();
                    if (Convert.ToString(ds.Rows[0]["CertDate"]) == "")
                    {
                        TxtCertDate.Text = "";
                    }
                    else
                    {
                        TxtCertDate.Text = Convert.ToDateTime(ds.Rows[0]["CertDate"]).ToString("dd/MM/yyyy");
                    }
                    TxtLocationCode.Text = ds.Rows[0]["LocationCode"].ToString();
                    TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                    TxtAccQty.Text = ds.Rows[0]["AcceptedQty"].ToString();
                   
                    TxtReturnParty.Text = ds.Rows[0]["ReturnPartyQty"].ToString();
                    TxtReworkQty.Text = ds.Rows[0]["ReworkQty"].ToString();
                    TxtPendingGrn.Text = ds.Rows[0]["ConAccpending"].ToString();
                    txtinspNoNew.Text = ds.Rows[0]["inspNo"].ToString();
                    if (txtinspNoNew.Text != "")
                    {
                        if (TxtPartyType.Text == "Supplier")
                        {
                            txtinspDtnew.Text = Convert.ToDateTime(SW.SWGet_Name("InspDt", "TBL_SUPPINSPHD", "InspNo", txtinspNoNew.Text)).ToString("dd/MM/yyyy");
                        }
                        else
                        {
                            txtinspDtnew.Text = Convert.ToDateTime(SW.SWGet_Name("InspDt", "Tbl_SCInspHD", "InspNo", txtinspNoNew.Text)).ToString("dd/MM/yyyy");
                        }
                    }
                   
                   
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

     

        public void DisplayInner(String Type, String InspNo)
        {
            try
            {
                DtData1 = BL.GetConAccQtyAppDelete(Type, InspNo,"","","","","","","","","");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayCondAcptInner(String Type, String InspNo)
        {
            try
            {
                DTCondAcptData = BL.GetConAccQtyAppDelete(Type, InspNo,"","","","","","","","","");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayReworkInner(String Type, String InspNo)
        {
            try
            {
                DTReworkData = BL.GetConAccQtyAppDelete(Type, InspNo,"","","","","","","","","");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayInnerSl(String Type, String InspNo)
        {
            try
            {
                if (BtnSubmit.Text == "&Update")
                {
                    dtSl.Rows.Clear();
                    dtSl = BL.GetConAccQtyAppDelete("SelectInnerSl", Convert.ToString(GrdRecp1.CurrentRow.Cells[0].Value),"","","","","","","","","");
                    // dtSl = BL.GetConAccQtyAppDelete(Type, InspNo);
                    //GrdGrnSlMain.Rows.Clear();
                    //if (dtSl.Rows.Count > 0)
                    //{
                    //    for (int i = 0; i < dtSl.Rows.Count; i++)
                    //    {
                    //        GrdGrnSlMain.Rows.Add();
                    //        GrdGrnSlMain.Rows[i].Cells[0].Value = dtSl.Rows[i]["MfgLocationCode"].ToString();
                    //        GrdGrnSlMain.Rows[i].Cells[1].Value = dtSl.Rows[i]["BatchNo"].ToString();
                    //        GrdGrnSlMain.Rows[i].Cells[2].Value = dtSl.Rows[i]["SerialNo"].ToString();
                    //        GrdGrnSlMain.Rows[i].Cells[3].Value = dtSl.Rows[i]["BSlNo"].ToString();
                    //        if (Convert.ToInt32(dtSl.Rows[i]["Accepted"]) == 1)
                    //        {
                    //            GrdGrnSlMain.Rows[i].Cells[4].Value = true;

                    //        }
                    //        else
                    //        {
                    //            GrdGrnSlMain.Rows[i].Cells[4].Value = false;

                    //        }
                    //        if (Convert.ToInt32(dtSl.Rows[i]["Rejected"]) == 1)
                    //        {
                    //            GrdGrnSlMain.Rows[i].Cells[5].Value = true;

                    //        }
                    //        else
                    //        {
                    //            GrdGrnSlMain.Rows[i].Cells[5].Value = false;

                    //        }
                    //        //GrdGrnSlMain.Rows[i].Cells[4].Value = dtSl.Rows[i]["Accepted"].ToString();
                    //        //GrdGrnSlMain.Rows[i].Cells[5].Value = dtSl.Rows[i]["Rejected"].ToString();
                    //        TxtSlAccpQty.Text = dtSl.Rows[0]["TotalAcceptedQty"].ToString();
                    //        TxtSlRejQty.Text = dtSl.Rows[0]["TotalRejQty"].ToString();
                    //    }
                    //}
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAccYear_KeyPress(object sender, KeyPressEventArgs e)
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


        private void TxtInspDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                //if (StrAction == "Submit" || StrAction == "UPDATE" || StrAction == "Edit" || StrAction == "DELETE")
                //{
                //    int keyascii = 0;
                //    keyascii = Convert.ToInt32(e.KeyChar);
                //    if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                //    {
                //        if (SW.SWDateChar(keyascii) != 0)
                //        {
                //            e.Handled = true;
                //            SW.SWDate(keyascii, TxtInspDate);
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
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInspDate_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtInspDate.Text.Length < 10)
                {
                    SW.IsDate(TxtInspDate.Text);
                    TxtInspDate.Clear();
                }
                else
                {
                    if (SW1.ValidateLeafYear(TxtInspDate) == false)
                    {
                        if (SW.SWValidateDate(Convert.ToDateTime(TxtInspDate.Text).ToString("MM/dd/yyyy")) == false)
                        {
                            MessageBox.Show("Inspection Date Should be Within the Accounting Year", SW.strCompanyName);
                            TxtInspDate.Clear();
                        }
                    }
                    else
                    {
                        MessageBox.Show("Invalid date");
                    }
                }

            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtSuppCode_DoubleClick(object sender, EventArgs e)
        {
            //try
            //{
            //    if (BtnSubmit.Text == "&Submit")
            //    {
            //        Callsearch("SUPPLIER");
            //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SUPPINSP");
            //        FrmV.Show(this);
            //    }
            //}
            //catch (Exception Ex)
            //{
            //    MessageBox.Show(Ex.Message.ToString());
            //}
        }

        private void TxtSuppCode_Enter(object sender, EventArgs e)
        {
            //try
            //{
            //    if (BtnSubmit.Text == "&Submit")
            //    {
            //        SW.VisibleF1Hlp(LblS3, LblHelp, 0);
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtSuppCode_KeyDown(object sender, KeyEventArgs e)
        {
            //try
            //{
            //    if (BtnSubmit.Text == "&Submit")
            //    {
            //        int keyCode = (int)Keys.F1;
            //        if ((int)e.KeyCode == keyCode)
            //        {
            //            Callsearch("SUPPLIER");
            //            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SUPPINSP");
            //            FrmV.Show(this);
            //        }
            //        else
            //        {
            //            e.SuppressKeyPress = false;
            //            e.Handled = true;
            //        }
            //    }
            //    e.Handled = true;
            //}
            //catch (Exception Ex)
            //{
            //    MessageBox.Show(Ex.Message.ToString());
            //}
        }

        private void TxtSuppCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    if (BtnSubmit.Text == "&Submit")
            //    {
            //        Callsearch("SUPPLIER");
            //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SUPPINSP");
            //        FrmV.Show(this);
            //        e.Handled = true;
            //    }
            //    e.Handled = true;
            //}
            //catch (Exception Ex)
            //{
            //    MessageBox.Show(Ex.Message.ToString());
            //}
        }

        private void TxtSuppCode_Leave(object sender, EventArgs e)
        {
            //LblHelp.Visible = false;
        }

        private void TxtSuppName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtGrnNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ITEM");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ConditionQtyApp");
                FrmV.Show(this);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtGrnNo_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(LblS5, LblHelp, 0);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtGrnNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("ITEM");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ConditionQtyApp");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtGrnNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                Callsearch("ITEM");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ConditionQtyApp");
                FrmV.Show(this);
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtGrnNo_Leave(object sender, EventArgs e)
        {
            LblHelp.Visible = false;
        }

        private void TxtGrnDate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtGrnDate);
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

        private void TxtGrnDate_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtGrnDate.Text != "")
                {
                    if (TxtGrnDate.Text.Length < 10)
                    {
                        SW.IsDate(TxtGrnDate.Text);
                        TxtGrnDate.Clear();
                        TxtGrnDate.Focus();
                    }
                    else if (TxtGrnDate.Text != "")
                    {
                        if (SW.EntryDtChkGrt("GRN Date", Convert.ToDateTime(TxtInspDate.Text), Convert.ToDateTime(TxtGrnDate.Text), "Inspection Date") == false)
                        {
                            TxtGrnDate.Text = "";
                            TxtGrnDate.Focus();
                        }
                    }
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtGroupCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtGroupName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtItemName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtUom_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtRecdQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = false;
        }

        private void TxtInspQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtInspQty.Text), e);
        }

        private void TxtInspQty_Leave(object sender, EventArgs e)
        {
            try
            {
                
                if (TxtInspQty.Text.ToString() == "")
                {
                    TxtInspQty.Text = "0";
                }
                if ((Convert.ToDouble(TxtPendingGrn.Text)) < Convert.ToDouble(TxtInspQty.Text))
                {
                    MessageBox.Show("Conditional Accepted Qty  should not be greater then Pending Quantity", SW.strCompanyName);
                    TxtInspQty.Text = "0";
                    TxtAccQty.Text = "0";
                    TxtRejQty.Text = "0";
                    TxtInspQty.Focus();
                    return;
                }


            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnRejReason_Click(object sender, EventArgs e)
        {
            try
            {
                if (TxtReturnParty.Text != "")
                {
                    if (float.Parse(TxtReturnParty.Text.Trim()) > 0)
                    {
                       
                        GrbReason.Visible = true;
                        GrbReason.BringToFront();
                       TxtInnRejQty.Text = TxtReturnParty.Text;
                        TxtInnGrnNo.Text = TxtGrnNo.Text;
                        txtInnGrnDt.Text = TxtGrnDate.Text;
                        TxtInnInsNo.Text = TxtInspNo.Text;
                        TxtInnInsDt.Text = TxtInspDate.Text;
                        GrdRejReason.Rows[0].Cells[0].Selected = true;
                        GrdRejReason.CurrentCell = GrdRejReason.Rows[0].Cells[0];
                    }
                    if (DtData1.Rows.Count >= 1)
                    {
                        FillInnerGrid(DtData1, "DtData1");
                    }
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtRejQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    SW.SWNumeric(TxtRejQty.Text, e);
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtRejQty_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtRejQty.Text == "")
                {
                    TxtRejQty.Text = "0";
                }
               
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

      
      
      
     

        
        private void TxtInspBy_Leave(object sender, EventArgs e)
        {
            LblHelp1.Visible = false;
        }

        private void TxtAppBy_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("APPBY");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ConditionQtyApp");
                FrmV.Show(this);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtAppBy_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(label8, LblHelp1, 0);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAppBy_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("APPBY");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ConditionQtyApp");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtAppBy_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                Callsearch("APPBY");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ConditionQtyApp");
                FrmV.Show(this);
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtAppBy_Leave(object sender, EventArgs e)
        {
            LblHelp1.Visible = false;
        }

        private void TxtCertDate_Enter(object sender, EventArgs e)
        {
            try
            {
                // SW.VisibleF1Hlp(DTP4, LblDate, 0);
                //LblDate.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCertDate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtCertDate);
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

        private void TxtCertDate_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtCertDate.Text != "")
                {
                    if (TxtCertDate.Text.Length < 10)
                    {
                        SW.IsDate(TxtCertDate.Text);
                        TxtCertDate.Clear();
                        TxtCertDate.Focus();
                    }
                    else if (TxtCertDate.Text != "")
                    {
                        if (SW.EntryDtChk("Test Certification Date", Convert.ToDateTime(TxtInspDate.Text), Convert.ToDateTime(TxtCertDate.Text), "Inspection Date") == false)
                        {
                            TxtCertDate.Text = "";
                            TxtCertDate.Focus();
                        }
                    }
                }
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
                TxtInspDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            //try
            //{
            //    TxtGrnDate.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

       

        private void DTP4_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtCertDate.Text = Convert.ToDateTime(DTP4.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdRejReason_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdRejReason.CurrentCell.ColumnIndex == 0)
                {
                    LblHelpIn.Visible = true;
                }
                if (GrdRejReason.RowCount > 1)
                {
                    LblDelRow1.Visible = true;
                }
                else
                {
                    LblDelRow1.Visible = false;
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void GrdRejReason_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdRejReason.CurrentCell.ColumnIndex == 0)
                {
                    LblHelpIn.Visible = false;
                }
                if (GrdRejReason.RowCount > 1)
                {
                    LblInsRow1.Visible = true;
                }
                else
                {
                    LblInsRow1.Visible = false;
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void GrdRejReason_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdRejReason.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("REASON");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ConditionQtyApp");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdRejReason_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdRejReason, 0, 13);
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdRejReason.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("REASON");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ConditionQtyApp");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                if (e.KeyCode == Keys.F2)
                {
                    String REASONCODE;
                    REASONCODE = Convert.ToString(GrdRejReason.CurrentRow.Cells[0].Value);
                    SW.STRowDelete(GrdRejReason);
                    InnerDataDelF2(DtData1, REASONCODE);
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdRejReason.Rows.Insert(GrdRejReason.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdRejReason);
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
                if (TxtReturnParty.Text != string.Empty)
                {
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtData1")
                    {
                        GrdRejReason.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData1.Rows[inti]["AppNo"].ToString() == TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text.Trim()))
                            {
                                GrdRejReason.Rows.Add();
                                GrdRejReason.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["REASONCODE"].ToString();
                                GrdRejReason.Rows[intr].Cells[1].Value = SW.SWGet_Name("REASONName", "Tbl_Reason", "REASONCODE", Convert.ToString(GrdRejReason.Rows[intr].Cells[0].Value));
                                GrdRejReason.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["QTY"].ToString();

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

       

        private void FillReworkInnerGrid(DataTable DataReworkTab, string st4)
        {
            try
            {
                if (TxtReworkQty.Text != string.Empty)
                {
                    string str = null;
                    str = DataReworkTab.ToString();
                    if (st4 == "DtReworkData")
                    {
                        GrdReworkReason.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataReworkTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DTReworkData.Rows[inti]["ReworkAppNo"].ToString() == TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text.Trim()))
                            {
                                GrdReworkReason.Rows.Add();
                                GrdReworkReason.Rows[intr].Cells[0].Value = DataReworkTab.Rows[inti]["ReworkREASONCODE"].ToString();
                                GrdReworkReason.Rows[intr].Cells[1].Value = SW.SWGet_Name("REASONName", "Tbl_Reason", "ReasonCode", Convert.ToString(GrdReworkReason.Rows[intr].Cells[0].Value));
                                GrdReworkReason.Rows[intr].Cells[2].Value = DataReworkTab.Rows[inti]["ReworkQTY"].ToString();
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

        

        private void InnerDataDelSl(DataTable DT1)
        {
            try
            {
                String INSPNO = Convert.ToString(TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;

                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((dtSl.Rows[j - 1]["InspNo"].ToString() == INSPNO))
                        {
                            dtSl.Rows.Remove(dtSl.Rows[j - 1]);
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

        private void InnerDataDel(DataTable DT1)
        {
            try
            {
                String INSPNO = Convert.ToString(TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;

                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData1.Rows[j - 1]["AppNo"].ToString() == INSPNO))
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

        private void InnerDataDelF2(DataTable DT1, String ReasonCode)
        {
            try
            {
                String VntInspNo = Convert.ToString(TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData1.Rows[j - 1]["AppNo"].ToString() == VntInspNo) && (DtData1.Rows[j - 1]["REASONCODE"].ToString() == ReasonCode))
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

        private void InnerReworkDataDel(DataTable DT2)
        {
            try
            {
                String INSPNO = Convert.ToString(TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT2.Rows.Count;

                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DTReworkData.Rows[j - 1]["ReworkAppNo"].ToString() == INSPNO))
                        {
                            DTReworkData.Rows.Remove(DTReworkData.Rows[j - 1]);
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

        private void InnerReworkDataDelF2(DataTable DT2, String ReasonCode)
        {
            try
            {
                String VntInspNo = Convert.ToString(TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT2.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DTReworkData.Rows[j - 1]["ReworkAppNo"].ToString() == VntInspNo) && (DTReworkData.Rows[j - 1]["ReworkREASONCODE"].ToString() == ReasonCode))
                        {
                            DTReworkData.Rows.Remove(DTReworkData.Rows[j - 1]);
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

        private void InnerAcptDataDel(DataTable DT3)
        {
            try
            {
                String INSPNO = Convert.ToString(TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT3.Rows.Count;

                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DTAcptData.Rows[j - 1]["AppNo"].ToString() == INSPNO))
                        {
                            DTAcptData.Rows.Remove(DTAcptData.Rows[j - 1]);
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

        private void InnerAcptDataDelF2(DataTable DT3, String ReasonCode)
        {
            try
            {
                String VntInspNo = Convert.ToString(TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT3.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DTAcptData.Rows[j - 1][0].ToString() == VntInspNo) && (DTAcptData.Rows[j - 1][1].ToString() == ReasonCode))
                        {
                            DTAcptData.Rows.Remove(DTAcptData.Rows[j - 1]);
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

       

        private bool ChkInnerGridQty(DataTable DataTab)
        {
            Double RejQty = 0, RejDtQty = 0;
            bool StrFlag = true;
            try
            {
                RejQty = Convert.ToDouble(TxtRejQty.Text);
                StrFlag = true;
                int inti = 0;
                int intj = 0;
                intj = DataTab.Rows.Count;
                RejDtQty = 0;
                int intr = 0;
                intr = 0;
                for (inti = 0; inti <= intj - 1; inti++)
                {
                    if (DataTab == DtData1)
                    {
                        if (DtData1.Rows[inti]["AppNo"].ToString() == TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text.Trim())
                        {
                            RejDtQty = RejDtQty + Convert.ToDouble(DataTab.Rows[inti]["QTY"].ToString());
                            intr += 1;
                        }
                    }
                }
                if (RejQty != RejDtQty)
                {
                    MessageBox.Show("Rejected Quantity and Reason Quantity Mismatch", SW.strCompanyName);
                    StrFlag = false;
                    goto End;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        End:
            return StrFlag;
        }

        private void TxtInnInsNo_KeyDown(object sender, KeyEventArgs e)
        {
            e.SuppressKeyPress = true;
        }

        private void TxtInnInsNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtInnInsDt_KeyDown(object sender, KeyEventArgs e)
        {
            e.SuppressKeyPress = true;
        }

        private void TxtInnInsDt_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtInnGrnNo_KeyDown(object sender, KeyEventArgs e)
        {
            e.SuppressKeyPress = true;
        }

        private void TxtInnGrnNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void txtInnGrnDt_KeyDown(object sender, KeyEventArgs e)
        {
            e.SuppressKeyPress = true;
        }

        private void txtInnGrnDt_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtInnRejQty_KeyDown(object sender, KeyEventArgs e)
        {
            e.SuppressKeyPress = true;
        }

        private void TxtInnRejQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtAccYear_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtSuppName_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtGroupName_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtItemName_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtUom_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtGroupCode_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtRecdQty_KeyDown(object sender, KeyEventArgs e)
        {
       

        }

        private void TxtBillNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtBillNo_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtCertNo_Validated(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "New" || StrAction == "ADD")
                {
                    if (TxtCertNo.Text != "")
                    {
                        String Tmpvar = "";
                        Tmpvar = SW.SWGetTblFld("CertNo", "TBL_ConAccQtyApprovalHD", "PartyCode", TxtSuppCode.Text, "Accyear", TxtAccYear.Text, "CertNo", TxtCertNo.Text);
                        if (Tmpvar != "")
                        {
                            if (MessageBox.Show("This Test Certification No Already Exist", SW.strCompanyName, MessageBoxButtons.OK) == DialogResult.OK)
                            {
                                TxtCertNo.Clear();
                                TxtCertNo.Focus();
                            }
                        }
                    }
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }


      

        private void GrdRejReason_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdRejReason);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }


        private void FrmRecInsp_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
              //  SW.SetFunctionalrights("Quality", "Receiving Inspection");
                SW.SWFormButtonStatus(this, "Exit");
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

        private void DTP2_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtGrnDate.Text != "")
                {
                    if (SW.EntryDtChkGrt("GRN Date", Convert.ToDateTime(TxtInspDate.Text), Convert.ToDateTime(TxtGrnDate.Text), "Inspection Date") == false)
                    {
                        TxtGrnDate.Text = "";
                        TxtGrnDate.Focus();
                    }
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

       

        private void DTP4_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtCertDate.Text != "")
                {
                    if (SW.EntryDtChk("Test Certification Date", Convert.ToDateTime(TxtInspDate.Text), Convert.ToDateTime(TxtCertDate.Text), "InspDt") == false)
                    {
                        TxtCertDate.Text = "";
                        TxtCertDate.Focus();
                    }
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
                if (BtnSubmit.Text == "&Submit")
                {



                    if (SW.ChkRepeatData("TBL_ConAccQtyApprovalHD", "ConAppNo", TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text))
                    {
                      
                    StrAction = "Save";

                    }
                }
                else
                {

                StrAction = "Update";
                }
                if (ChkInnerReasonQty() == false)
                {
                    return;
                }
                if (ChkInnerGridRwQty(DTReworkData) == false)
                {
                    return;
                }
                if (ChkInnerGridReturntopartyQty(DtData1) == false)
                {
                    return;
                }

                
                    Double Rejtotal = 0;
                    Rejtotal = Convert.ToDouble(TxtReworkQty.Text) + Convert.ToDouble(TxtReturnParty.Text);
                    if (Convert.ToDouble(TxtRejQty.Text) == Math.Round(Rejtotal, 2))
                    {
                    }
                    else
                    {
                        MessageBox.Show("Total RejQty Mismatched", SW.strCompanyName);
                        return;
                    }

                if (SW.ValidateForm(this))
                {
                    Double InspTotal = 0;
                        InspTotal = Convert.ToDouble(TxtAccQty.Text)  + Convert.ToDouble(TxtRejQty.Text);
                        if (Convert.ToDouble(TxtInspQty.Text) == Math.Round(InspTotal, 2))
                        {
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                            }
                        }
                        else
                        {
                            return;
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
            try
            {
               
                DataTable dt = new DataTable();
                dt = BL.GetConAccQtyAppDelete("Fill", "", "", "", "", "", "", "", "", "", MdlAuto.StrAccYear);
                GrdRecp1.DataSource = dt;
                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void FillGrid1()
        {
            try
            {
                
                DataTable dt = new DataTable();
                dt = BL.GetConAccQtyAppDelete("Fill1", "", "", "", "", "", "", "", "", "", MdlAuto.StrAccYear);
                GrdRecp1.DataSource = dt;
               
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
                if (Convert.ToString(GrdRecp1.CurrentRow.Cells["ConAppNo"].Value) != "" || Convert.ToString(GrdRecp1.CurrentRow.Cells["ConAppNo"].Value) != null)
                {
                    if (GrdRecp1.CurrentCell.ColumnIndex == 0)
                    {
                       // SW.SetFunctionalrights("Quality", "Receiving Inspection");
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";

                        string sp = Convert.ToString(GrdRecp1.CurrentRow.Cells["ConAppNo"].Value);
                        string[] no = sp.Split('/');
                        TxtInspNo.Text = no[0].Substring(no[0].Length - 5, 5);
                        TxtAccYear.Text = no[1];
                        TxtInspDate.Text = Convert.ToDateTime(SW.SWGet_Name("AppDt", "TBL_ConAccQtyApprovalHD", "ConAppNo", sp)).ToString("dd/MM/yyyy");
                        DisplayHeaderTable("SelectHd", sp);
                        DisplayInner("SelectInner", sp);
                        DisplayReworkInner("SelectReworkInner", sp);
                        digit();
                        tbRecp.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");
                        TxtLocationCode.Focus();
                    }
                    else if (GrdRecp1.CurrentCell.ColumnIndex == 1)
                    {
                        StrAction = "Delete";
                        TxtInspNo.Text = Convert.ToString(GrdRecp1.CurrentRow.Cells["ConAppNo"].Value);
                  
                       // SW.SetFunctionalrights("Quality", "Receiving Inspection");
                        SW.SWFormButtonStatus(this, "Update");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }

                        
                        
                       if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                string sp = Convert.ToString(GrdRecp1.CurrentRow.Cells["ConAppNo"].Value);
                                
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.GetConAccQtyAppDelete("Delete", Convert.ToString(GrdRecp1.CurrentRow.Cells["ConAppNo"].Value), "", "", "", "", "", "", "", "", "");
                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                if (StrDeleteErrorResult == "547")
                                {
                                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                }
                                else if (StrDeleteErrorResult == "No Error")
                                {
                                    MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    TxtInsp1.Clear();
                                    FillGrid();
                                    TxtReworkQty.Clear();
                                    TxtReturnParty.Clear();
                                    StrAction = "Save";
                                    BtnSubmit.Text = "&Submit";
                                    label17.Visible = true;
                                    label36.Visible = false;
                                }
                                else
                                {
                                    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                }
                                GrdRejReason.Rows.Clear();
                              
                                TxtInsp1.Clear();
                                SW.SWCntrlsClear(this);
                         
                                TxtAppBy.Text = MdlAuto.StrUserName;
                                FillGrid();
                                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                                CodeGen();
                            }

                       // }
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

        private void tbRecp_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (tbRecp.SelectedTab.Text == "Edit")
                {
                   
                   
                    if (TxtLocationCode.Text == "")
                    {
                        SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    }
                    //TxtInspBy.Text = MdlAuto.StrUserName;
                    TxtAccQty.ReadOnly = false;
                    //TxtCondAcptQty.ReadOnly = false;
                    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    }
                    
                   // StrAction = "Cancel";
                    //SW.SetFunctionalrights("Quality", "Receiving Inspection");
                  //  SW.SWFormButtonStatus(this, "Cancel");
                    CodeGen();
                    txtItem1.ForeColor = Color.Gray;
                    txtItem1.Text = "Press F1 For Help";
                    this.txtItem1.Leave += new System.EventHandler(this.txtItem1_Leave);
                    this.txtItem1.Enter += new System.EventHandler(this.txtItem1_Enter);
                    txtSupplier1.ForeColor = Color.Gray;
                    txtSupplier1.Text = "Press F1 For Help";
                    this.txtSupplier1.Leave += new System.EventHandler(this.txtSupplier1_Leave);
                    this.txtSupplier1.Enter += new System.EventHandler(this.txtSupplier1_Enter);
                    TxtInsp1.ForeColor = Color.Gray;
                    TxtInsp1.Text = "Press F1 For Help";
                    this.TxtInsp1.Leave += new System.EventHandler(this.TxtInsp1_Leave);
                    this.TxtInsp1.Enter += new System.EventHandler(this.TxtInsp1_Enter);
                    txtGrn1.ForeColor = Color.Gray;
                    txtGrn1.Text = "Press F1 For Help";
                    this.txtGrn1.Leave += new System.EventHandler(this.txtGrn1_Leave);
                    this.txtGrn1.Enter += new System.EventHandler(this.txtGrn1_Enter);
                    txtLocation1.ForeColor = Color.Gray;
                    txtLocation1.Text = "Press F1 For Help";
                    this.txtLocation1.Leave += new System.EventHandler(this.txtLocation1_Leave);
                    this.txtLocation1.Enter += new System.EventHandler(this.txtLocation1_Enter);
                    FillGrid1();
                }
                else
                {
                    if (StrAction == "Cancel")
                    {

                       TxtAccQty.ReadOnly = false;
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        digit();
                         PnlPendingGRN.SendToBack();
                        PnlPendingGRN.Visible = false;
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
                    StrAction = "Cancel";

                    SW.SetFunctionalrights("Quality", "Receiving Inspection");
                    SW.SWFormButtonStatus(this, StrAction);
                   // Dt2.Rows.Clear();
                   // DtData1.Rows.Clear();
                  //  DTCondAcptData.Rows.Clear();
                    DTReworkData.Rows.Clear();
                   
                    GrdRejReason.Rows.Clear();
                    TxtReworkQty.Clear();
                    TxtReturnParty.Clear();
                    SW.SWCntrlsClear(this);
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    TxtAccQty.ReadOnly = false;
                  
                    digit();
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    DTP1.Value = DateTime.Now;
                   /// FillGrid();
                    TxtAppBy.Text = MdlAuto.StrUserName;
                    TxtLocationCode.Focus();
                    //chkRetGrn.Checked = false;
                    CodeGen();
                    label17.Visible = true;
                    label36.Visible = false;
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
               
                txtItem1.ForeColor = Color.Gray;
                txtItem1.Text = "Press F1 For Help";
                this.txtItem1.Leave += new System.EventHandler(this.txtItem1_Leave);
                this.txtItem1.Enter += new System.EventHandler(this.txtItem1_Enter);
                txtSupplier1.ForeColor = Color.Gray;
                txtSupplier1.Text = "Press F1 For Help";
                this.txtSupplier1.Leave += new System.EventHandler(this.txtSupplier1_Leave);
                this.txtSupplier1.Enter += new System.EventHandler(this.txtSupplier1_Enter);
                TxtInsp1.ForeColor = Color.Gray;
                TxtInsp1.Text = "Press F1 For Help";
                this.TxtInsp1.Leave += new System.EventHandler(this.TxtInsp1_Leave);
                this.TxtInsp1.Enter += new System.EventHandler(this.TxtInsp1_Enter);
                txtGrn1.ForeColor = Color.Gray;
                txtGrn1.Text = "Press F1 For Help";
                this.txtGrn1.Leave += new System.EventHandler(this.txtGrn1_Leave);
                this.txtGrn1.Enter += new System.EventHandler(this.txtGrn1_Enter);
                txtLocation1.ForeColor = Color.Gray;
                txtLocation1.Text = "Press F1 For Help";
                this.txtLocation1.Leave += new System.EventHandler(this.txtLocation1_Leave);
                this.txtLocation1.Enter += new System.EventHandler(this.txtLocation1_Enter);
          //TxtInsp1.Clear();
             
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                FillGrid();
                TxtInsp1.Focus();

               
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmRecInsp_Activated(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text == "")
                {
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                }
                SW.SetFunctionalrights("Quality", "Receiving Inspection");
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsSales", "Parent", "SupplierInspection", "MenuName", "Update", "Count", "2", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsSales", "Parent", "SupplierInspection", "MenuName", "Delete", "Count", "2", "UserName", MdlAuto.StrUserName, "", "");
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

        private void TxtInsp1_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("INSPNO");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ConditionQtyApp");
                FrmV.Show(this);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtInsp1_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;

                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("INSPNO");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ConditionQtyApp");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                    TxtInsp1.Clear();
                }
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtInsp1_KeyPress(object sender, KeyPressEventArgs e)
        {

            try
            {
               
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar!=(int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("INSPNO");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ConditionQtyApp");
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

        private void TxtInsp1_TextChanged(object sender, EventArgs e)
        {
            //try
            //{
            //    if (TxtInsp1.Text != "")
            //    {
            //        DataTable dt = new DataTable();
            //        dt = BL.GetConAccQtyAppDelete("SelectHd", TxtInsp1.Text,"","");
            //        int rows = dt.Rows.Count;
            //        GrdRecp1.Rows.Clear();
            //        for (int i = 0; i < rows; i++)
            //        {
            //            GrdRecp1.Rows.Add();
            //            GrdRecp1.Rows[i].Cells[0].Value = dt.Rows[i]["InspNo"].ToString();
            //            GrdRecp1.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["InspDt"]).ToString("dd/MM/yyyy");
            //            GrdRecp1.Rows[i].Cells[2].Value = dt.Rows[i]["SuppCode"].ToString();
            //            GrdRecp1.Rows[i].Cells[3].Value = SW.SWGet_Name("PartyName", "Tbl_VendorHd", "PartyCode", Convert.ToString(GrdRecp1.Rows[i].Cells[2].Value));
            //            GrdRecp1.Rows[i].Cells[4].Value = dt.Rows[i]["GRNNo"].ToString();
            //            GrdRecp1.Rows[i].Cells[5].Value = dt.Rows[i]["ItemCode"].ToString();
            //            GrdRecp1.Rows[i].Cells[6].Value = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdRecp1.Rows[i].Cells[5].Value));
            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    MessageBox.Show(ex.Message.ToString());
            //}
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

        private void GrdRecp1_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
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

        private void TxtInsp1_Enter(object sender, EventArgs e)
        {
            if (TxtInsp1.Text == "Press F1 For Help")
            {
                TxtInsp1.Text = "";
                TxtInsp1.ForeColor = Color.Black;
            }
        }

        private void TxtInsp1_Leave(object sender, EventArgs e)
        {
            if (TxtInsp1.Text.Length == 0)
            {
                TxtInsp1.Text = "Press F1 For Help";
                TxtInsp1.ForeColor = Color.LightGray;
            }
        }

        private void BtnOk_Click(object sender, EventArgs e)
        {
            try
            {
                InnerDataDel(DtData1);
                Double qty = Convert.ToDouble(TxtReturnParty.Text);
                Double count = 0.0;
                Double a = 0.0;
                for (int i = 0; i < GrdRejReason.Rows.Count - 1; i++)
                {
                    count = Convert.ToDouble(GrdRejReason.Rows[i].Cells[2].Value);
                    a = a + count;
                }
                for (int i = 0; i < GrdRejReason.RowCount - 1; i++)
                {
                    if (Convert.ToString(GrdRejReason.Rows[i].Cells[0].Value) == "" || Convert.ToString(GrdRejReason.Rows[i].Cells[0].Value) == null)
                    {
                        MessageBox.Show("Reason Code should not be empty", SW.strCompanyName);
                        GrdRejReason.Rows[i].Cells[2].Value = 0.00;
                        GrdRejReason.Rows.Clear();
                        goto Skip;
                    }
                    else
                    {
                        if (qty != a)
                        {

                            if (TxtPartyType.Text == "Supplier")
                            {
                                MessageBox.Show("Total Quantity mismatch with Return To Party Quantity::" + qty, SW.strCompanyName);
                                return;
                            }
                            else
                            {
                                MessageBox.Show("Total Quantity mismatch with Scrap Quantity::" + qty, SW.strCompanyName);
                                return;
                            }

                        }
                    }
                }

                for (int i = 0; i < GrdRejReason.RowCount - 1; i++)
                {
                    String com = TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text;
                    DRow2 = DtData1.NewRow();
                    DRow2["AppNo"] = Convert.ToString(com);
                    DRow2["SLNO"] = Convert.ToInt32(i + 1);
                    DRow2["REASONCODE"] = Convert.ToString(GrdRejReason.Rows[i].Cells[0].Value);
                    DRow2["QTY"] = Convert.ToString(GrdRejReason.Rows[i].Cells[2].Value);
                    if (TxtPartyType.Text == "Supplier")
                    {
                        DRow2["StockType"] = "ReturnToParty";
                    }
                    else
                    {
                        DRow2["StockType"] = "Scarp";
                    }
                   
                    DtData1.Rows.Add(DRow2);
                    DtAllocate1 = DtData1;
                }
              
                SW.SWTxtBoxVisibleTrue(this);
                SW.SWLabelVisibleTrue(this);
                groupBox1.Visible = true;
                groupBox2.Visible = true;
               
                GrbReason.Visible = false;
                BtnRejReason.Visible = true;
              
                DTP1.Visible = true;
              
            
                DTP4.Visible = true;
                LblHelp.Visible = false;
                LblDate.Visible = false;
            Skip:
                return;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            try
            {
               
                SW.SWTxtBoxVisibleTrue(this);
                SW.SWLabelVisibleTrue(this);
                BtnSubmit.Visible = true;
                BtnCancel.Visible = true;
                groupBox1.Visible = true;
                groupBox2.Visible = true;
              
                GrbReason.Visible = false;
                BtnRejReason.Visible = true;
                DTP1.Visible = true;
               // DTP2.Visible = true;
             
                DTP4.Visible = true;
                GrdRejReason.Rows.Clear();
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }
        private void BtnSlOk_Click(object sender, EventArgs e)
        {
            try
            {
                CellCalc();
                Double TotSlQty = 0;
                TotSlQty = Convert.ToDouble(TxtSlAccpQty.Text) + Convert.ToDouble(TxtSlRejQty.Text) + Convert.ToDouble(TxtSlCondAcpt.Text) + Convert.ToDouble(TxtSlRework.Text);
                if (Convert.ToDouble(TxtSlQty.Text) == TotSlQty)
                {
                    InnerDataDelSl(dtSl);
                    Double qty = Convert.ToDouble(TxtRejQty.Text);
                    Double count = 0.0;
                    Double a = 0.0;
                    for (int i = 0; i < GrdRejReason.Rows.Count - 1; i++)
                    {
                        count = Convert.ToDouble(GrdRejReason.Rows[i].Cells[2].Value);
                        a = a + count;
                    }

                    for (int i = 0; i < GrdGrnSlMain.RowCount - 1; i++)
                    {
                        if ((Convert.ToBoolean(GrdGrnSlMain.Rows[i].Cells[4].Value) == true) || (Convert.ToBoolean(GrdGrnSlMain.Rows[i].Cells[5].Value) == true) || (Convert.ToBoolean(GrdGrnSlMain.Rows[i].Cells[6].Value) == true) || (Convert.ToBoolean(GrdGrnSlMain.Rows[i].Cells[7].Value) == true))
                        {
                            String com = TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text;
                            DRowSl = dtSl.NewRow();
                            DRowSl["InspNo"] = Convert.ToString(com);
                            // DRow2["SLNO"] = Convert.ToInt32(i + 1);
                            DRowSl["MfgLocationCode"] = Convert.ToString(GrdGrnSlMain.Rows[i].Cells[0].Value);
                            DRowSl["BatchNo"] = Convert.ToString(GrdGrnSlMain.Rows[i].Cells[1].Value);
                            DRowSl["SerialNo"] = Convert.ToString(GrdGrnSlMain.Rows[i].Cells[2].Value);
                            DRowSl["BSlNo"] = Convert.ToString(GrdGrnSlMain.Rows[i].Cells[3].Value);
                            if (Convert.ToBoolean(GrdGrnSlMain.Rows[i].Cells[4].Value) == true)
                            {
                                DRowSl["Accepted"] = "1";
                            }
                            else
                            {
                                DRowSl["Accepted"] = "0";
                            }


                            if (Convert.ToBoolean(GrdGrnSlMain.Rows[i].Cells[5].Value) == true)
                            {
                                DRowSl["ConditionalAccepted"] = "1";
                            }
                            else
                            {
                                DRowSl["ConditionalAccepted"] = "0";
                            }

                            if (Convert.ToBoolean(GrdGrnSlMain.Rows[i].Cells[6].Value) == true)
                            {
                                DRowSl["Rework"] = "1";
                            }
                            else
                            {
                                DRowSl["Rework"] = "0";
                            }

                            if (Convert.ToBoolean(GrdGrnSlMain.Rows[i].Cells[7].Value) == true)
                            {
                                DRowSl["Rejected"] = "1";
                            }
                            else
                            {
                                DRowSl["Rejected"] = "0";
                            }

                            DRowSl["TotalAcceptedQty"] = TxtSlAccpQty.Text;
                            DRowSl["TotalRejQty"] = TxtSlRejQty.Text;
                            DRowSl["TotalCondiAcptQty"] = TxtSlCondAcpt.Text;
                            DRowSl["TotalReworkQty"] = TxtSlRework.Text;
                            DRowSl["SLNO"] = Convert.ToInt32(i + 1);
                            dtSl.Rows.Add(DRowSl);
                            DtAllocateSl = dtSl;
                        }
                    }
                    groupBox1.Visible = true;
                    groupBox2.Visible = true;
                   
                    PnlGrnserial.Visible = false;
                    TxtAccQty.Text = TxtSlAccpQty.Text;
                    //TxtCondAcptQty.Text = TxtSlCondAcpt.Text;
                    TxtReworkQty.Text = TxtSlRework.Text;
                    TxtReturnParty.Text = TxtSlRejQty.Text;
                    TxtRejQty.Text = Convert.ToString(Convert.ToDouble(TxtInspQty.Text) - Convert.ToDouble(TxtAccQty.Text));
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

        private void BtnSlCancel_Click(object sender, EventArgs e)
        {
            groupBox1.Visible = true;
            groupBox2.Visible = true;
          
            PnlGrnserial.SendToBack();
        }

        private void ChkSlAccQty_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkSlAccQty.Checked == true)
            {
                for (int i = 0; i < GrdGrnSlMain.Rows.Count - 1; i++)
                {
                    GrdGrnSlMain.Rows[i].Cells[4].Value = true;
                    GrdGrnSlMain.Rows[i].Cells[5].Value = false;
                    GrdGrnSlMain.Rows[i].Cells[6].Value = false;
                    GrdGrnSlMain.Rows[i].Cells[7].Value = false;
                }
                CellCalc();
            }
            else
            {
                for (int i = 0; i < GrdGrnSlMain.Rows.Count - 1; i++)
                {
                    GrdGrnSlMain.Rows[i].Cells[4].Value = false;
                }
                CellCalc();
            }
        }

        private void GrdGrnSlMain_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            CellCalc();
        }
        private void GrdGrnSlMain_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            int count = 0;
            int count1 = 0;
            int count2 = 0;
            int count3 = 0;
            for (int k = 0; k < GrdGrnSlMain.Rows.Count - 1; k++)
            {
                if (Convert.ToInt32(GrdGrnSlMain.Rows[k].Cells[4].Value) == 1)
                {
                    GrdGrnSlMain.Rows[k].Cells[4].Value = true;
                    if (Convert.ToBoolean(GrdGrnSlMain.Rows[k].Cells[4].Value) == true)
                    {
                        count++;
                    }
                }              

                else if (Convert.ToInt32(GrdGrnSlMain.Rows[k].Cells[5].Value) == 1)
                {
                    GrdGrnSlMain.Rows[k].Cells[5].Value = true;
                    if (Convert.ToBoolean(GrdGrnSlMain.Rows[k].Cells[5].Value) == true)
                    {
                        count1++;
                    }
                }

                else if (Convert.ToInt32(GrdGrnSlMain.Rows[k].Cells[6].Value) == 1)
                {
                    GrdGrnSlMain.Rows[k].Cells[6].Value = true;
                    if (Convert.ToBoolean(GrdGrnSlMain.Rows[k].Cells[6].Value) == true)
                    {
                        count2++;
                    }
                }

                else if (Convert.ToInt32(GrdGrnSlMain.Rows[k].Cells[7].Value) == 1)
                {
                    GrdGrnSlMain.Rows[k].Cells[7].Value = true;
                    if (Convert.ToBoolean(GrdGrnSlMain.Rows[k].Cells[7].Value) == true)
                    {
                        count3++;
                    }
                }
                else
                {
                    GrdGrnSlMain.Rows[k].Cells[4].Value = false;
                    GrdGrnSlMain.Rows[k].Cells[5].Value = false;
                    GrdGrnSlMain.Rows[k].Cells[6].Value = false;
                    GrdGrnSlMain.Rows[k].Cells[7].Value = false;
                }
                TxtSlAccpQty.Text = count.ToString();
                TxtSlRejQty.Text = count3.ToString();
                TxtSlCondAcpt.Text = count1.ToString();
                TxtSlRework.Text = count2.ToString();
            }
        }

        private void GrdGrnSlMain_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

            //for (int i = 0; i < GrdGrnSlMain.Rows.Count; i++)
            //{
            // if (Convert.ToBoolean(GrdGrnSlMain.Rows[i].Cells[5].Value) == true)

            if (GrdGrnSlMain.CurrentCell.ColumnIndex == 4 || GrdGrnSlMain.CurrentCell.ColumnIndex == 5 || GrdGrnSlMain.CurrentCell.ColumnIndex == 6 || GrdGrnSlMain.CurrentCell.ColumnIndex == 7)
            {
                if (Convert.ToBoolean(GrdGrnSlMain.CurrentRow.Cells[5].Selected) == true)
                {
                    GrdGrnSlMain.CurrentRow.Cells[4].Value = false;
                    GrdGrnSlMain.CurrentRow.Cells[6].Value = false;
                    GrdGrnSlMain.CurrentRow.Cells[7].Value = false;
                }
                else if (Convert.ToBoolean(GrdGrnSlMain.CurrentRow.Cells[4].Selected) == true)
                {
                    GrdGrnSlMain.CurrentRow.Cells[5].Value = false;
                    GrdGrnSlMain.CurrentRow.Cells[6].Value = false;
                    GrdGrnSlMain.CurrentRow.Cells[7].Value = false;
                }
                else if (Convert.ToBoolean(GrdGrnSlMain.CurrentRow.Cells[6].Selected) == true)
                {
                    GrdGrnSlMain.CurrentRow.Cells[5].Value = false;
                    GrdGrnSlMain.CurrentRow.Cells[4].Value = false;
                    GrdGrnSlMain.CurrentRow.Cells[7].Value = false;
                }
                else if (Convert.ToBoolean(GrdGrnSlMain.CurrentRow.Cells[7].Selected) == true)
                {
                    GrdGrnSlMain.CurrentRow.Cells[5].Value = false;
                    GrdGrnSlMain.CurrentRow.Cells[6].Value = false;
                    GrdGrnSlMain.CurrentRow.Cells[4].Value = false;
                }
            }
            CellCalc();

        }

        private void GrdGrnSlMain_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdGrnSlMain);
        }

        private void GrdGrnSlMain_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdGrnSlMain);
        }

        private void CellCalc()
        {

            int count = 0;
            int count1 = 0;
            int count2 = 0;
            int count3 = 0;
            for (int k = 0; k < GrdGrnSlMain.Rows.Count - 1; k++)
            {
                if (Convert.ToBoolean(GrdGrnSlMain.Rows[k].Cells[4].Value) == true)
                {
                    count++;
                }
                else if (Convert.ToBoolean(GrdGrnSlMain.Rows[k].Cells[5].Value) == true)
                {
                    count1++;
                }
                else if (Convert.ToBoolean(GrdGrnSlMain.Rows[k].Cells[6].Value) == true)
                {
                    count2++;
                }
                else if (Convert.ToBoolean(GrdGrnSlMain.Rows[k].Cells[7].Value) == true)
                {
                    count3++;
                }

                TxtSlAccpQty.Text = count.ToString();
                TxtSlRejQty.Text = count3.ToString();
                TxtSlCondAcpt.Text =  count1.ToString();
                TxtSlRework.Text = count2.ToString();
            }
        }

        private void TxtSlAccpQty_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtSlAccpQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtSlRejQty_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtSlRejQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ConditionQtyApp");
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

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ConditionQtyApp");
                    FrmV.Show(this);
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ConditionQtyApp");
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

        private void TxtLocationName_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtLocationName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                SW.VisibleF1Hlp(label10, LblHelp, 0);
            }
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            LblHelp.Visible = false;
            CodeGen();
        }

        private void TxtRecdQty_Leave(object sender, EventArgs e)
        {
            try
            {
                if (TxtInspQty.Text.ToString() == "")
                {
                    TxtInspQty.Text = "0";
                }
                if (TxtGRNQty.Text != "")
                {
                    if (Convert.ToDouble(TxtGRNQty.Text) < Convert.ToDouble(TxtInspQty.Text))
                    {
                        MessageBox.Show("Accepted Quantity should not be greater then Received Quantity", SW.strCompanyName);
                        TxtInspQty.Text = "0";
                        TxtRejQty.Text = "0";
                        TxtInspQty.Focus();
                        return;
                    }
                    else
                    {
                        Double PndGRN;
                        PndGRN = Convert.ToDouble(TxtGRNQty.Text) - Convert.ToDouble(TxtInspQty.Text);
                        TxtPendingGrn.Text = Math.Round(PndGRN,2).ToString();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void btnPending_Click(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    TxtGrpCode.Clear();
                    TxtGrpName.Clear();
                    TxtsItemName.Clear();
                    TxtSItemCode.Clear();
                    PendingGRNFill();
                    TxtAccQty.Clear();
                   
                    TxtRejQty.Clear();
                    TxtReworkQty.Clear();
                    TxtReturnParty.Clear();
                    TxtInspQty.Clear();
                    digit();
                    DtData1.Rows.Clear();
                    DTReworkData.Rows.Clear();
                    GrdReworkReason.Rows.Clear();
                    GrdRejReason.Rows.Clear();
                   
                   
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void PendingGRNFill()
        {
            PnlPendingGRN.Visible = true;
            DataTable Dt = new DataTable();
            PnlPendingGRN.BringToFront();
            DataTable DTPndGRn = new DataTable();
            DataTable DTPnd = new DataTable();
          
            if (MdlAuto.StrSelectedTab == 0 )
            {
                DTPndGRn = BL.GetConAccQtyAppDelete("FillPendingApproval", TxtLocationCode.Text, MdlAuto.StrAccFinalDate, "", "", "", "", "", "", "", "");
            }
            
            GrdPndGRN.Rows.Clear();
            
                for (int i = 0; i < DTPndGRn.Rows.Count; i++)
                {
                    GrdPndGRN.Rows.Add();
                    GrdPndGRN.Rows[i].Cells["PartyType"].Value = DTPndGRn.Rows[i]["Type"].ToString();
                    GrdPndGRN.Rows[i].Cells[1].Value = DTPndGRn.Rows[i]["inspno"].ToString();
                    GrdPndGRN.Rows[i].Cells["PartyCode"].Value = DTPndGRn.Rows[i]["PartyCode"].ToString();
                    GrdPndGRN.Rows[i].Cells["PartyName"].Value = DTPndGRn.Rows[i]["PartyName"].ToString();
                    GrdPndGRN.Rows[i].Cells["Grn"].Value = DTPndGRn.Rows[i]["GrnNo"].ToString();
                    GrdPndGRN.Rows[i].Cells["GrnDate"].Value = Convert.ToDateTime(DTPndGRn.Rows[i]["GRNDt"]).ToString("dd/MM/yyyy");
                    GrdPndGRN.Rows[i].Cells["SubGroup"].Value = DTPndGRn.Rows[i]["SubGroup"].ToString();
                    GrdPndGRN.Rows[i].Cells["PartCode"].Value = DTPndGRn.Rows[i]["ItemCode"].ToString();
                    GrdPndGRN.Rows[i].Cells["PartName"].Value = DTPndGRn.Rows[i]["ItemName"].ToString();
                    GrdPndGRN.Rows[i].Cells["GrnQty"].Value = DTPndGRn.Rows[i]["GrnQty"].ToString();
                    GrdPndGRN.Rows[i].Cells["PendingQty"].Value = DTPndGRn.Rows[i]["PndQty"].ToString();

                  }


        }

        private void GrdPndGRN_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdPndGRN);
        }

        private void GrdPndGRN_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdPndGRN.CurrentCell.ColumnIndex == 11 && Convert.ToString(GrdPndGRN.CurrentRow.Cells[0].Value) != "")
            {
               
                    PnlPendingGRN.Visible = false;
                    PnlPendingGRN.SendToBack();
                    TxtPartyType.Text= Convert.ToString(GrdPndGRN.CurrentRow.Cells["PartyType"].Value);
                    TxtSuppCode.Text = Convert.ToString(GrdPndGRN.CurrentRow.Cells["PartyCode"].Value);
                    TxtSuppName.Text = Convert.ToString(GrdPndGRN.CurrentRow.Cells["PartyName"].Value);

                    TxtGrnNo.Text = Convert.ToString(GrdPndGRN.CurrentRow.Cells["Grn"].Value);
                    TxtGrnDate.Text = (Convert.ToDateTime(GrdPndGRN.CurrentRow.Cells["GrnDate"].Value).ToString("dd/MM/yyyy"));
                    string Entrydate = "";
                    if (TxtPartyType.Text == "Supplier")
                    {
                         Entrydate = SW.SWGet_Name("EntryDate", "Tbl_SupGrnHd", "GrnNo", TxtGrnNo.Text);
                    }
                    else
                    {
                         Entrydate = SW.SWGet_Name("EntryDate", "tbl_SCGRNHd", "SCGrnNo", TxtGrnNo.Text);
                    }
                    string Time= Convert.ToDateTime(Entrydate).ToString("hh:mm tt");
                    if (Time == "12:00 AM")
                    {
                        TxtGrnTime.Text = "";
                    }
                    else
                    {
                        TxtGrnTime.Text = Time;
                    }
                    txtinspNoNew.Text = Convert.ToString(GrdPndGRN.CurrentRow.Cells[1].Value);
                    if (TxtPartyType.Text == "Supplier")
                    {
                        txtinspDtnew.Text = SW.SWGet_Name("InspDt", "TBL_SUPPINSPHD", "InspNo", txtinspNoNew.Text);
                    }
                    else
                    {
                        txtinspDtnew.Text = SW.SWGet_Name("InspDt", "Tbl_SCInspHD", "InspNo", txtinspNoNew.Text);
                    }
                    TxtGroupCode.Text = Convert.ToString(GrdPndGRN.CurrentRow.Cells["SubGroup"].Value);
                    TxtItemCode.Text = Convert.ToString(GrdPndGRN.CurrentRow.Cells["PartCode"].Value);
                    TxtItemName.Text = Convert.ToString(GrdPndGRN.CurrentRow.Cells["PartName"].Value);
                    TxtGRNQty.Text = Convert.ToString(GrdPndGRN.CurrentRow.Cells["GrnQty"].Value);
                    TxtPendingGrn.Text = Convert.ToString(GrdPndGRN.CurrentRow.Cells["PendingQty"].Value);
                    //TxtUom.Text = SW.SWGetTblFld("Uom", "ViwItem", "ItemCode", Convert.ToString(GrdPndGRN.CurrentRow.Cells[5].Value), "", "", "", "");
                    TxtUom.Text = SW.SWGet_Name("Uom", "ViwItemDetails", "ItemCode", Convert.ToString(GrdPndGRN.CurrentRow.Cells["PartCode"].Value));
                    if (TxtPartyType.Text == "Supplier")
                    {
                        label17.Visible = true;
                        label36.Visible = false;
                       
                    }
                    else
                    {
                        label17.Visible = false;
                        label36.Visible = true;
                      
                     }



                    TxtGroupName.Text = SW.SWGet_Name("SubGroupName", "Tbl_ItemSubGroup", "SubGroupCode", Convert.ToString(GrdPndGRN.CurrentRow.Cells["SubGroup"].Value));
                    
                     digit();
               


            }
        }

        private void TxtSearch_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if ((int)e.KeyCode == (int)Keys.Down)
                {
                    if (GrdPndGRN.Rows.Count > 0)
                    {
                        GrdPndGRN.Focus();
                        GrdPndGRN.Rows[0].Selected = true;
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

        private void TxtSearch_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((int)e.KeyChar == 13)
                {
                    if (GrdPndGRN.Rows.Count > 0)
                    {
                        SetDispVar();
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

        protected void SetDispVar()
        {
            if (GrdPndGRN.Rows.Count > 0 && GrdPndGRN.SelectedCells.Count > 0)
            {
                GrdPndGRN.CurrentRow.Cells["PartyType"].Value = Convert.ToString(GrdPndGRN.Rows[GrdPndGRN.CurrentRow.Index].Cells["PartyType"].Value);
                if (!string.IsNullOrEmpty(MdlAuto.Sfield2))
                {
                    GrdPndGRN.CurrentRow.Cells["PartyCode"].Value = Convert.ToString(GrdPndGRN.Rows[GrdPndGRN.CurrentRow.Index].Cells["PartyCode"].Value);
                }
                if (!string.IsNullOrEmpty(MdlAuto.Sfield3))
                {
                    GrdPndGRN.CurrentRow.Cells[2].Value = Convert.ToString(GrdPndGRN.Rows[GrdPndGRN.CurrentRow.Index].Cells[2].Value);
                }
                if (!string.IsNullOrEmpty(MdlAuto.Sfield4))
                {
                    GrdPndGRN.CurrentRow.Cells[3].Value = Convert.ToString(GrdPndGRN.Rows[GrdPndGRN.CurrentRow.Index].Cells[3].Value);
                }
                if (!string.IsNullOrEmpty(MdlAuto.Sfield5))
                {
                    GrdPndGRN.CurrentRow.Cells[4].Value = Convert.ToString(GrdPndGRN.Rows[GrdPndGRN.CurrentRow.Index].Cells[4].Value);
                }
                if (!string.IsNullOrEmpty(MdlAuto.Sfield6))
                {
                    GrdPndGRN.CurrentRow.Cells[5].Value = Convert.ToString(GrdPndGRN.Rows[GrdPndGRN.CurrentRow.Index].Cells[5].Value);
                }
                if (!string.IsNullOrEmpty(MdlAuto.Sfield7))
                {
                    GrdPndGRN.CurrentRow.Cells[6].Value = Convert.ToString(GrdPndGRN.Rows[GrdPndGRN.CurrentRow.Index].Cells[6].Value);
                }
                //selFlag = true;
            }
        }

        private void TxtSearch_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSearch.Text != "")
                {
                    AddPndGRNList();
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

        protected void AddPndGRNList()
        {
            if (TxtSItemCode.Text == "" && TxtGrpCode.Text == "")
            {


                SW.SWComSearch(" select distinct a.PartyCode,b.PartyName,a.GrnNo,a.GRNDt,a.ItemCode,c.SubGroup,c.ItemName,a.Type,a.pndqty,a.grnqty,a.inspNo from ViewConAccQtyApproval a ,Tbl_VendorHd b,ViwItemAllDetails c   where  a.PartyCode=b.partyCode and a.itemcode=c.ItemCode  and a.LocationCode = '" + TxtLocationCode.Text + "' and a.inspDt<=convert(datetime,'" + MdlAuto.StrAccFinalDate + "',103)", "ITEMK", "a.GrnNo", "a.GrnDt", this, "where", "GRN No", "GRN Date", "Desc", "b.PartyName", "Party Name", "a.ItemCode", "Item Code", "c.ItemName", "Item Name", "a.grnqty", "Condition Qty", "a.pndqty", "Pending Qty", "", 0, "");
               
                if (string.IsNullOrEmpty(TxtSearch.Text.Trim()))
                {
                    if (!string.IsNullOrEmpty(MdlAuto.TmpSortFld.Trim()) && !string.IsNullOrEmpty(MdlAuto.TmpSortFld.Trim()))
                    {
                        MdlAuto.strSelectSQL = ((((MdlAuto.strselectQuery + " order by ") + MdlAuto.TmpSortFld + " ") + MdlAuto.TmpOrder + ",") + MdlAuto.TmpSortFld1 + " ") + MdlAuto.TmpOrder;
                    }
                    else if (!string.IsNullOrEmpty(MdlAuto.TmpSortFld.Trim()))
                    {
                        MdlAuto.strSelectSQL = ((MdlAuto.strselectQuery + " order by ") + MdlAuto.TmpSortFld + " ") + MdlAuto.TmpOrder;
                    }
                    else
                    {
                        MdlAuto.strSelectSQL = ((MdlAuto.strselectQuery + " order by ") + MdlAuto.Sfield1 + " ") + MdlAuto.TmpOrder;
                    }
                }
                else
                {
                    if (MdlAuto.tmpSub.ToUpper() == ("Where").ToUpper())
                    {
                        if (!string.IsNullOrEmpty(MdlAuto.Sfield7))
                        {
                            MdlAuto.strSelectSQL = ((((((((((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield6 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield7 + " Like '%") + TxtSearch.Text.Trim() + "%' )";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield6))
                        {
                            MdlAuto.strSelectSQL = ((((((((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield6 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield5))
                        {
                            MdlAuto.strSelectSQL = ((((((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield4))
                        {
                            MdlAuto.strSelectSQL = ((((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield3))
                        {
                            MdlAuto.strSelectSQL = ((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield2))
                        {
                            MdlAuto.strSelectSQL = ((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else
                        {
                            MdlAuto.strSelectSQL = ((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                    }
                    else
                    {
                        if (!string.IsNullOrEmpty(MdlAuto.Sfield7))
                        {
                            MdlAuto.strSelectSQL = ((((((((((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield6 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield7 + " Like '%") + TxtSearch.Text.Trim() + "%' )";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield6))
                        {
                            MdlAuto.strSelectSQL = ((((((((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield6 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield5))
                        {
                            MdlAuto.strSelectSQL = ((((((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield4))
                        {
                            MdlAuto.strSelectSQL = ((((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield3))
                        {
                            MdlAuto.strSelectSQL = ((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield2))
                        {
                            MdlAuto.strSelectSQL = ((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else
                        {
                            MdlAuto.strSelectSQL = ((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                    }
                }

                SqlDataAdapter da = default(SqlDataAdapter);
                DataSet ds = new DataSet();
                DataTable DTPnd = new DataTable();
                SqlConnection co = SW.SwotConnection();
                da = new SqlDataAdapter(MdlAuto.strSelectSQL, co);
                da.Fill(ds, "ListItems");
                if (ds.Tables[0].Rows.Count > 0)
                {
                    LblNoRecordFound.Visible = false;
                    GrdPndGRN.Rows.Clear();
                    for (int i = 0; i < ds.Tables[0].Rows.Count; i++)
                    {
                        GrdPndGRN.Rows.Add();

                        GrdPndGRN.Rows[i].Cells["PartyType"].Value = ds.Tables[0].Rows[i]["Type"].ToString();
                        GrdPndGRN.Rows[i].Cells[1].Value = ds.Tables[0].Rows[i]["inspno"].ToString();
                        GrdPndGRN.Rows[i].Cells["PartyCode"].Value = ds.Tables[0].Rows[i]["PartyCode"].ToString();
                        GrdPndGRN.Rows[i].Cells["PartyName"].Value = ds.Tables[0].Rows[i]["PartyName"].ToString(); 
                        GrdPndGRN.Rows[i].Cells["GrnDate"].Value = Convert.ToDateTime(ds.Tables[0].Rows[i]["GRNDt"]).ToString("dd/MM/yyyy");
                        GrdPndGRN.Rows[i].Cells["Grn"].Value = ds.Tables[0].Rows[i]["GrnNo"].ToString();
                        GrdPndGRN.Rows[i].Cells["SubGroup"].Value = ds.Tables[0].Rows[i]["SubGroup"].ToString();
                        GrdPndGRN.Rows[i].Cells["PartCode"].Value = ds.Tables[0].Rows[i]["ItemCode"].ToString();
                        GrdPndGRN.Rows[i].Cells["PartName"].Value = ds.Tables[0].Rows[i]["ItemName"].ToString();
                        GrdPndGRN.Rows[i].Cells["GrnQty"].Value = ds.Tables[0].Rows[i]["GrnQty"].ToString();
                        GrdPndGRN.Rows[i].Cells["PendingQty"].Value = ds.Tables[0].Rows[i]["PndQty"].ToString();

                       
                    }
                   
                }
                else
                {
                    GrdPndGRN.Rows.Clear();
                    LblNoRecordFound.Visible = true;
                }
                TxtSearch.Focus();
            }
            else
            {
                if (TxtGrpCode.Text != "" && TxtSItemCode.Text =="")
                {
                    SW.SWComSearch(" select distinct a.PartyCode,b.PartyName,a.GrnNo,a.GRNDt,a.ItemCode,c.SubGroup,c.ItemName,a.Type,a.pndqty,a.grnqty,a.inspNo from ViewConAccQtyApproval a ,Tbl_VendorHd b,ViwItemAllDetails c   where  a.PartyCode=b.partyCode and a.itemcode=c.ItemCode  and c.MainGroup='" + TxtGrpCode.Text + "' and a.inspDt<=convert(datetime,'" + MdlAuto.StrAccFinalDate + "',103)", "ITEMK", "a.GrnNo", "a.GrnDt", this, "where", "GRN No", "GRN Date", "Desc", "b.PartyName", "Party Name", "a.ItemCode", "Item Code", "c.ItemName", "Item Name", "a.grnqty", "Condition Qty", "a.pndqty", "Pending Qty", "", 0, "");

                    
                   
                 
                    if (string.IsNullOrEmpty(TxtSearch.Text.Trim()))
                    {
                        if (!string.IsNullOrEmpty(MdlAuto.TmpSortFld.Trim()) && !string.IsNullOrEmpty(MdlAuto.TmpSortFld.Trim()))
                        {
                            MdlAuto.strSelectSQL = ((((MdlAuto.strselectQuery + " order by ") + MdlAuto.TmpSortFld + " ") + MdlAuto.TmpOrder + ",") + MdlAuto.TmpSortFld1 + " ") + MdlAuto.TmpOrder;
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.TmpSortFld.Trim()))
                        {
                            MdlAuto.strSelectSQL = ((MdlAuto.strselectQuery + " order by ") + MdlAuto.TmpSortFld + " ") + MdlAuto.TmpOrder;
                        }
                        else
                        {
                            MdlAuto.strSelectSQL = ((MdlAuto.strselectQuery + " order by ") + MdlAuto.Sfield1 + " ") + MdlAuto.TmpOrder;
                        }
                    }
                    else
                    {
                        if (MdlAuto.tmpSub.ToUpper() == ("Where").ToUpper())
                        {
                            if (!string.IsNullOrEmpty(MdlAuto.Sfield7))
                            {
                                MdlAuto.strSelectSQL = ((((((((((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield6 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield7 + " Like '%") + TxtSearch.Text.Trim() + "%' )";
                            }
                            else if (!string.IsNullOrEmpty(MdlAuto.Sfield6))
                            {
                                MdlAuto.strSelectSQL = ((((((((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield6 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                            else if (!string.IsNullOrEmpty(MdlAuto.Sfield5))
                            {
                                MdlAuto.strSelectSQL = ((((((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                            else if (!string.IsNullOrEmpty(MdlAuto.Sfield4))
                            {
                                MdlAuto.strSelectSQL = ((((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                            else if (!string.IsNullOrEmpty(MdlAuto.Sfield3))
                            {
                                MdlAuto.strSelectSQL = ((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                            else if (!string.IsNullOrEmpty(MdlAuto.Sfield2))
                            {
                                MdlAuto.strSelectSQL = ((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                            else
                            {
                                MdlAuto.strSelectSQL = ((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                        }
                        else
                        {
                            if (!string.IsNullOrEmpty(MdlAuto.Sfield7))
                            {
                                MdlAuto.strSelectSQL = ((((((((((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield6 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield7 + " Like '%") + TxtSearch.Text.Trim() + "%' )";
                            }
                            else if (!string.IsNullOrEmpty(MdlAuto.Sfield6))
                            {
                                MdlAuto.strSelectSQL = ((((((((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield6 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                            else if (!string.IsNullOrEmpty(MdlAuto.Sfield5))
                            {
                                MdlAuto.strSelectSQL = ((((((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                            else if (!string.IsNullOrEmpty(MdlAuto.Sfield4))
                            {
                                MdlAuto.strSelectSQL = ((((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                            else if (!string.IsNullOrEmpty(MdlAuto.Sfield3))
                            {
                                MdlAuto.strSelectSQL = ((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                            else if (!string.IsNullOrEmpty(MdlAuto.Sfield2))
                            {
                                MdlAuto.strSelectSQL = ((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                            else
                            {
                                MdlAuto.strSelectSQL = ((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                        }
                    }

                    SqlDataAdapter da = default(SqlDataAdapter);
                    DataSet ds = new DataSet();
                    DataTable DTPnd = new DataTable();
                    SqlConnection co = SW.SwotConnection();
                    da = new SqlDataAdapter(MdlAuto.strSelectSQL, co);
                    da.Fill(ds, "ListItems");
                    if (ds.Tables[0].Rows.Count > 0)
                    {
                        LblNoRecordFound.Visible = false;
                        GrdPndGRN.Rows.Clear();
                        for (int i = 0; i < ds.Tables[0].Rows.Count; i++)
                        {
                           
                        GrdPndGRN.Rows[i].Cells["PartyType"].Value = ds.Tables[0].Rows[i]["Type"].ToString();
                        GrdPndGRN.Rows[i].Cells[1].Value = ds.Tables[0].Rows[i]["inspno"].ToString();
                        GrdPndGRN.Rows[i].Cells["PartyCode"].Value = ds.Tables[0].Rows[i]["PartyCode"].ToString();
                        GrdPndGRN.Rows[i].Cells["PartyName"].Value = ds.Tables[0].Rows[i]["PartyName"].ToString(); 
                        GrdPndGRN.Rows[i].Cells["GrnDate"].Value = Convert.ToDateTime(ds.Tables[0].Rows[i]["GRNDt"]).ToString("dd/MM/yyyy");
                        GrdPndGRN.Rows[i].Cells["Grn"].Value = ds.Tables[0].Rows[i]["GrnNo"].ToString();
                        GrdPndGRN.Rows[i].Cells["SubGroup"].Value = ds.Tables[0].Rows[i]["SubGroup"].ToString();
                        GrdPndGRN.Rows[i].Cells["PartCode"].Value = ds.Tables[0].Rows[i]["ItemCode"].ToString();
                        GrdPndGRN.Rows[i].Cells["PartName"].Value = ds.Tables[0].Rows[i]["ItemName"].ToString();
                        GrdPndGRN.Rows[i].Cells["GrnQty"].Value = ds.Tables[0].Rows[i]["GrnQty"].ToString();
                        GrdPndGRN.Rows[i].Cells["PendingQty"].Value = ds.Tables[0].Rows[i]["PndQty"].ToString();
                            


                        }
                       
                    }
                    else
                    {
                        GrdPndGRN.Rows.Clear();
                        LblNoRecordFound.Visible = true;
                    }
                    TxtSearch.Focus();
                }
                else if(TxtSItemCode.Text !="" && TxtGrpCode.Text =="")
                    {

                        SW.SWComSearch(" select distinct a.PartyCode,b.PartyName,a.GrnNo,a.GRNDt,a.ItemCode,c.SubGroup,c.ItemName,a.Type,a.pndqty,a.grnqty,a.inspNo from ViewConAccQtyApproval a ,Tbl_VendorHd b,ViwItemAllDetails c   where  a.PartyCode=b.partyCode and a.itemcode=c.ItemCode  and a.ItemCode='" + TxtSItemCode.Text + "' and a.LocationCode = '" + TxtLocationCode.Text + "' and a.inspDt<=convert(datetime,'" + MdlAuto.StrAccFinalDate + "',103)", "ITEMK", "a.GrnNo", "a.GrnDt", this, "where", "GRN No", "GRN Date", "Desc", "b.PartyName", "Party Name", "a.ItemCode", "Item Code", "c.ItemName", "Item Name", "a.grnqty", "Condition Qty", "a.pndqty", "Pending Qty", "", 0, "");

                        
                       

                    if (string.IsNullOrEmpty(TxtSearch.Text.Trim()))
                    {
                        if (!string.IsNullOrEmpty(MdlAuto.TmpSortFld.Trim()) && !string.IsNullOrEmpty(MdlAuto.TmpSortFld.Trim()))
                        {
                            MdlAuto.strSelectSQL = ((((MdlAuto.strselectQuery + " order by ") + MdlAuto.TmpSortFld + " ") + MdlAuto.TmpOrder + ",") + MdlAuto.TmpSortFld1 + " ") + MdlAuto.TmpOrder;
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.TmpSortFld.Trim()))
                        {
                            MdlAuto.strSelectSQL = ((MdlAuto.strselectQuery + " order by ") + MdlAuto.TmpSortFld + " ") + MdlAuto.TmpOrder;
                        }
                        else
                        {
                            MdlAuto.strSelectSQL = ((MdlAuto.strselectQuery + " order by ") + MdlAuto.Sfield1 + " ") + MdlAuto.TmpOrder;
                        }
                    }
                    else
                    {
                        if (MdlAuto.tmpSub.ToUpper() == ("Where").ToUpper())
                        {
                            if (!string.IsNullOrEmpty(MdlAuto.Sfield7))
                            {
                                MdlAuto.strSelectSQL = ((((((((((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield6 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield7 + " Like '%") + TxtSearch.Text.Trim() + "%' )";
                            }
                            else if (!string.IsNullOrEmpty(MdlAuto.Sfield6))
                            {
                                MdlAuto.strSelectSQL = ((((((((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield6 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                            else if (!string.IsNullOrEmpty(MdlAuto.Sfield5))
                            {
                                MdlAuto.strSelectSQL = ((((((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                            else if (!string.IsNullOrEmpty(MdlAuto.Sfield4))
                            {
                                MdlAuto.strSelectSQL = ((((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                            else if (!string.IsNullOrEmpty(MdlAuto.Sfield3))
                            {
                                MdlAuto.strSelectSQL = ((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                            else if (!string.IsNullOrEmpty(MdlAuto.Sfield2))
                            {
                                MdlAuto.strSelectSQL = ((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                            else
                            {
                                MdlAuto.strSelectSQL = ((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                        }
                        else
                        {
                            if (!string.IsNullOrEmpty(MdlAuto.Sfield7))
                            {
                                MdlAuto.strSelectSQL = ((((((((((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield6 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield7 + " Like '%") + TxtSearch.Text.Trim() + "%' )";
                            }
                            else if (!string.IsNullOrEmpty(MdlAuto.Sfield6))
                            {
                                MdlAuto.strSelectSQL = ((((((((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield6 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                            else if (!string.IsNullOrEmpty(MdlAuto.Sfield5))
                            {
                                MdlAuto.strSelectSQL = ((((((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                            else if (!string.IsNullOrEmpty(MdlAuto.Sfield4))
                            {
                                MdlAuto.strSelectSQL = ((((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                            else if (!string.IsNullOrEmpty(MdlAuto.Sfield3))
                            {
                                MdlAuto.strSelectSQL = ((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                            else if (!string.IsNullOrEmpty(MdlAuto.Sfield2))
                            {
                                MdlAuto.strSelectSQL = ((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                            else
                            {
                                MdlAuto.strSelectSQL = ((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                        }
                    }

                    SqlDataAdapter da = default(SqlDataAdapter);
                    DataSet ds = new DataSet();
                    DataTable DTPnd = new DataTable();
                    SqlConnection co = SW.SwotConnection();
                    da = new SqlDataAdapter(MdlAuto.strSelectSQL, co);
                    da.Fill(ds, "ListItems");
                    if (ds.Tables[0].Rows.Count > 0)
                    {
                        LblNoRecordFound.Visible = false;
                        GrdPndGRN.Rows.Clear();
                        for (int i = 0; i < ds.Tables[0].Rows.Count; i++)
                        {
                            GrdPndGRN.Rows.Add();
                            GrdPndGRN.Rows[i].Cells["PartyType"].Value = ds.Tables[0].Rows[i]["Type"].ToString();
                            GrdPndGRN.Rows[i].Cells[1].Value = ds.Tables[0].Rows[i]["inspno"].ToString();
                            GrdPndGRN.Rows[i].Cells["PartyCode"].Value = ds.Tables[0].Rows[i]["PartyCode"].ToString();
                            GrdPndGRN.Rows[i].Cells["PartyName"].Value = ds.Tables[0].Rows[i]["PartyName"].ToString();
                            GrdPndGRN.Rows[i].Cells["GrnDate"].Value = Convert.ToDateTime(ds.Tables[0].Rows[i]["GRNDt"]).ToString("dd/MM/yyyy");
                            GrdPndGRN.Rows[i].Cells["Grn"].Value = ds.Tables[0].Rows[i]["GrnNo"].ToString();
                            GrdPndGRN.Rows[i].Cells["SubGroup"].Value = ds.Tables[0].Rows[i]["SubGroup"].ToString();
                            GrdPndGRN.Rows[i].Cells["PartCode"].Value = ds.Tables[0].Rows[i]["ItemCode"].ToString();
                            GrdPndGRN.Rows[i].Cells["PartName"].Value = ds.Tables[0].Rows[i]["ItemName"].ToString();
                            GrdPndGRN.Rows[i].Cells["GrnQty"].Value = ds.Tables[0].Rows[i]["GrnQty"].ToString();
                            GrdPndGRN.Rows[i].Cells["PendingQty"].Value = ds.Tables[0].Rows[i]["PndQty"].ToString();
                           

                               


                        }
                    
                    }
                    else
                    {
                        GrdPndGRN.Rows.Clear();
                        LblNoRecordFound.Visible = true;
                    }
                    TxtSearch.Focus();
                }
                 else if(TxtSItemCode.Text !="" && TxtGrpCode.Text !="")
                    {



                        SW.SWComSearch(" select distinct a.PartyCode,b.PartyName,a.GrnNo,a.GRNDt,a.ItemCode,c.SubGroup,c.ItemName,a.Type,a.pndqty,a.grnqty,a.inspNo from ViewConAccQtyApproval a ,Tbl_VendorHd b,ViwItemAllDetails c   where  a.PartyCode=b.partyCode and a.itemcode=c.ItemCode  and c.MainGroup='" + TxtGrpCode.Text + "' and a.ItemCode='" + TxtSItemCode.Text + "'  and a.LocationCode = '" + TxtLocationCode.Text + "' and a.inspDt<=convert(datetime,'" + MdlAuto.StrAccFinalDate + "',103)", "ITEMK", "a.GrnNo", "a.GrnDt", this, "where", "GRN No", "GRN Date", "Desc", "b.PartyName", "Party Name", "a.ItemCode", "Item Code", "c.ItemName", "Item Name", "a.grnqty", "Condition Qty", "a.pndqty", "Pending Qty", "", 0, "");
                       

                        
                     
                    if (string.IsNullOrEmpty(TxtSearch.Text.Trim()))
                    {
                        if (!string.IsNullOrEmpty(MdlAuto.TmpSortFld.Trim()) && !string.IsNullOrEmpty(MdlAuto.TmpSortFld.Trim()))
                        {
                            MdlAuto.strSelectSQL = ((((MdlAuto.strselectQuery + " order by ") + MdlAuto.TmpSortFld + " ") + MdlAuto.TmpOrder + ",") + MdlAuto.TmpSortFld1 + " ") + MdlAuto.TmpOrder;
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.TmpSortFld.Trim()))
                        {
                            MdlAuto.strSelectSQL = ((MdlAuto.strselectQuery + " order by ") + MdlAuto.TmpSortFld + " ") + MdlAuto.TmpOrder;
                        }
                        else
                        {
                            MdlAuto.strSelectSQL = ((MdlAuto.strselectQuery + " order by ") + MdlAuto.Sfield1 + " ") + MdlAuto.TmpOrder;
                        }
                    }
                    else
                    {
                        if (MdlAuto.tmpSub.ToUpper() == ("Where").ToUpper())
                        {
                            if (!string.IsNullOrEmpty(MdlAuto.Sfield7))
                            {
                                MdlAuto.strSelectSQL = ((((((((((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield6 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield7 + " Like '%") + TxtSearch.Text.Trim() + "%' )";
                            }
                            else if (!string.IsNullOrEmpty(MdlAuto.Sfield6))
                            {
                                MdlAuto.strSelectSQL = ((((((((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield6 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                            else if (!string.IsNullOrEmpty(MdlAuto.Sfield5))
                            {
                                MdlAuto.strSelectSQL = ((((((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                            else if (!string.IsNullOrEmpty(MdlAuto.Sfield4))
                            {
                                MdlAuto.strSelectSQL = ((((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                            else if (!string.IsNullOrEmpty(MdlAuto.Sfield3))
                            {
                                MdlAuto.strSelectSQL = ((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                            else if (!string.IsNullOrEmpty(MdlAuto.Sfield2))
                            {
                                MdlAuto.strSelectSQL = ((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                            else
                            {
                                MdlAuto.strSelectSQL = ((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                        }
                        else
                        {
                            if (!string.IsNullOrEmpty(MdlAuto.Sfield7))
                            {
                                MdlAuto.strSelectSQL = ((((((((((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield6 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield7 + " Like '%") + TxtSearch.Text.Trim() + "%' )";
                            }
                            else if (!string.IsNullOrEmpty(MdlAuto.Sfield6))
                            {
                                MdlAuto.strSelectSQL = ((((((((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield6 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                            else if (!string.IsNullOrEmpty(MdlAuto.Sfield5))
                            {
                                MdlAuto.strSelectSQL = ((((((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                            else if (!string.IsNullOrEmpty(MdlAuto.Sfield4))
                            {
                                MdlAuto.strSelectSQL = ((((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                            else if (!string.IsNullOrEmpty(MdlAuto.Sfield3))
                            {
                                MdlAuto.strSelectSQL = ((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                            else if (!string.IsNullOrEmpty(MdlAuto.Sfield2))
                            {
                                MdlAuto.strSelectSQL = ((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                            else
                            {
                                MdlAuto.strSelectSQL = ((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                        }
                    }

                    SqlDataAdapter da = default(SqlDataAdapter);
                    DataSet ds = new DataSet();
                    DataTable DTPnd = new DataTable();
                    SqlConnection co = SW.SwotConnection();
                    da = new SqlDataAdapter(MdlAuto.strSelectSQL, co);
                    da.Fill(ds, "ListItems");
                    if (ds.Tables[0].Rows.Count > 0)
                    {
                        LblNoRecordFound.Visible = false;
                        GrdPndGRN.Rows.Clear();
                        for (int i = 0; i < ds.Tables[0].Rows.Count; i++)
                        {
                            GrdPndGRN.Rows.Add();
                            GrdPndGRN.Rows[i].Cells["PartyType"].Value = ds.Tables[0].Rows[i]["Type"].ToString();
                            GrdPndGRN.Rows[i].Cells[1].Value = ds.Tables[0].Rows[i]["inspno"].ToString();
                            GrdPndGRN.Rows[i].Cells["PartyCode"].Value = ds.Tables[0].Rows[i]["PartyCode"].ToString();
                            GrdPndGRN.Rows[i].Cells["PartyName"].Value = ds.Tables[0].Rows[i]["PartyName"].ToString();
                            GrdPndGRN.Rows[i].Cells["GrnDate"].Value = Convert.ToDateTime(ds.Tables[0].Rows[i]["GRNDt"]).ToString("dd/MM/yyyy");
                            GrdPndGRN.Rows[i].Cells["Grn"].Value = ds.Tables[0].Rows[i]["GrnNo"].ToString();
                            GrdPndGRN.Rows[i].Cells["SubGroup"].Value = ds.Tables[0].Rows[i]["SubGroup"].ToString();
                            GrdPndGRN.Rows[i].Cells["PartCode"].Value = ds.Tables[0].Rows[i]["ItemCode"].ToString();
                            GrdPndGRN.Rows[i].Cells["PartName"].Value = ds.Tables[0].Rows[i]["ItemName"].ToString();
                            GrdPndGRN.Rows[i].Cells["GrnQty"].Value = ds.Tables[0].Rows[i]["GrnQty"].ToString();
                            GrdPndGRN.Rows[i].Cells["PendingQty"].Value = ds.Tables[0].Rows[i]["PndQty"].ToString();
                           

                           

                        }
                        //LockDt = BL.Autolock("SupInspInsert", DtAllocate3, "");
                        //DtData3.Rows.Clear();
                        //DtAllocate3.Rows.Clear();
                    }
                    else
                    {
                        GrdPndGRN.Rows.Clear();
                        LblNoRecordFound.Visible = true;
                    }
                    TxtSearch.Focus();
                }
                    
            }

        }

        private void BtnPndGRN_Click(object sender, EventArgs e)
        {
            TxtSearch.Clear();
            TxtGrpCode.Clear();
            TxtGrpName.Clear();
            TxtSItemCode.Clear();
            TxtsItemName.Clear();

            SW.SWComSearch(" select distinct a.PartyCode,b.PartyName,a.GrnNo,a.GRNDt,a.ItemCode,c.SubGroup,c.ItemName,a.Type,a.pndqty,a.grnqty,a.inspNo from ViewConAccQtyApproval a ,Tbl_VendorHd b,ViwItemAllDetails c   where  a.PartyCode=b.partyCode and a.itemcode=c.ItemCode  and a.LocationCode = '" + TxtLocationCode.Text + "'  and a.inspDt<=convert(datetime,'" + MdlAuto.StrAccFinalDate + "',103)", "ITEMK", "a.GrnNo", "a.GrnDt", this, "where", "GRN No", "GRN Date", "Desc", "b.PartyName", "Party Name", "a.ItemCode", "Item Code", "c.ItemName", "Item Name", "a.grnqty", "Condition Qty", "a.pndqty", "Pending Qty", "", 0, "");
           


            
            if (string.IsNullOrEmpty(TxtSearch.Text.Trim()))
            {
                if (!string.IsNullOrEmpty(MdlAuto.TmpSortFld.Trim()) && !string.IsNullOrEmpty(MdlAuto.TmpSortFld.Trim()))
                {
                    MdlAuto.strSelectSQL = ((((MdlAuto.strselectQuery + " order by ") + MdlAuto.TmpSortFld + " ") + MdlAuto.TmpOrder + ",") + MdlAuto.TmpSortFld1 + " ") + MdlAuto.TmpOrder;
                }
                else if (!string.IsNullOrEmpty(MdlAuto.TmpSortFld.Trim()))
                {
                    MdlAuto.strSelectSQL = ((MdlAuto.strselectQuery + " order by ") + MdlAuto.TmpSortFld + " ") + MdlAuto.TmpOrder;
                }
                else
                {
                    MdlAuto.strSelectSQL = ((MdlAuto.strselectQuery + " order by ") + MdlAuto.Sfield1 + " ") + MdlAuto.TmpOrder;
                }
            }
            else
            {
                if (MdlAuto.tmpSub.ToUpper() == ("Where").ToUpper())
                {
                    if (!string.IsNullOrEmpty(MdlAuto.Sfield7))
                    {
                        MdlAuto.strSelectSQL = ((((((((((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield6 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield7 + " Like '%") + TxtSearch.Text.Trim() + "%' )";
                    }
                    else if (!string.IsNullOrEmpty(MdlAuto.Sfield6))
                    {
                        MdlAuto.strSelectSQL = ((((((((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield6 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                    }
                    else if (!string.IsNullOrEmpty(MdlAuto.Sfield5))
                    {
                        MdlAuto.strSelectSQL = ((((((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                    }
                    else if (!string.IsNullOrEmpty(MdlAuto.Sfield4))
                    {
                        MdlAuto.strSelectSQL = ((((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                    }
                    else if (!string.IsNullOrEmpty(MdlAuto.Sfield3))
                    {
                        MdlAuto.strSelectSQL = ((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                    }
                    else if (!string.IsNullOrEmpty(MdlAuto.Sfield2))
                    {
                        MdlAuto.strSelectSQL = ((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                    }
                    else
                    {
                        MdlAuto.strSelectSQL = ((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%')";
                    }
                }
                else
                {
                    if (!string.IsNullOrEmpty(MdlAuto.Sfield7))
                    {
                        MdlAuto.strSelectSQL = ((((((((((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield6 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield7 + " Like '%") + TxtSearch.Text.Trim() + "%' )";
                    }
                    else if (!string.IsNullOrEmpty(MdlAuto.Sfield6))
                    {
                        MdlAuto.strSelectSQL = ((((((((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield6 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                    }
                    else if (!string.IsNullOrEmpty(MdlAuto.Sfield5))
                    {
                        MdlAuto.strSelectSQL = ((((((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                    }
                    else if (!string.IsNullOrEmpty(MdlAuto.Sfield4))
                    {
                        MdlAuto.strSelectSQL = ((((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                    }
                    else if (!string.IsNullOrEmpty(MdlAuto.Sfield3))
                    {
                        MdlAuto.strSelectSQL = ((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                    }
                    else if (!string.IsNullOrEmpty(MdlAuto.Sfield2))
                    {
                        MdlAuto.strSelectSQL = ((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                    }
                    else
                    {
                        MdlAuto.strSelectSQL = ((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%')";
                    }
                }
            }

            SqlDataAdapter da = default(SqlDataAdapter);
            DataSet ds = new DataSet();
            DataTable DTPnd = new DataTable();
            SqlConnection co = SW.SwotConnection();
            da = new SqlDataAdapter(MdlAuto.strSelectSQL, co);
            da.Fill(ds, "ListItems");
            if (ds.Tables[0].Rows.Count > 0)
            {
                LblNoRecordFound.Visible = false;
                GrdPndGRN.Rows.Clear();
                for (int i = 0; i < ds.Tables[0].Rows.Count; i++)
                {
                    GrdPndGRN.Rows.Add();
                    GrdPndGRN.Rows[i].Cells["PartyType"].Value = ds.Tables[0].Rows[i]["Type"].ToString();
                    GrdPndGRN.Rows[i].Cells[1].Value = ds.Tables[0].Rows[i]["inspno"].ToString();
                    GrdPndGRN.Rows[i].Cells["PartyCode"].Value = ds.Tables[0].Rows[i]["PartyCode"].ToString();
                    GrdPndGRN.Rows[i].Cells["PartyName"].Value = ds.Tables[0].Rows[i]["PartyName"].ToString();
                    GrdPndGRN.Rows[i].Cells["GrnDate"].Value = Convert.ToDateTime(ds.Tables[0].Rows[i]["GRNDt"]).ToString("dd/MM/yyyy");
                    GrdPndGRN.Rows[i].Cells["Grn"].Value = ds.Tables[0].Rows[i]["GrnNo"].ToString();
                    GrdPndGRN.Rows[i].Cells["SubGroup"].Value = ds.Tables[0].Rows[i]["SubGroup"].ToString();
                    GrdPndGRN.Rows[i].Cells["PartCode"].Value = ds.Tables[0].Rows[i]["ItemCode"].ToString();
                    GrdPndGRN.Rows[i].Cells["PartName"].Value = ds.Tables[0].Rows[i]["ItemName"].ToString();
                    GrdPndGRN.Rows[i].Cells["GrnQty"].Value = ds.Tables[0].Rows[i]["GrnQty"].ToString();
                    GrdPndGRN.Rows[i].Cells["PendingQty"].Value = ds.Tables[0].Rows[i]["PndQty"].ToString();
                           

                    }
                
            }
           
            TxtSearch.Focus();
        }

        private void BtnClose_Click(object sender, EventArgs e)
        {
            PnlPendingGRN.Visible = false;
            PnlPendingGRN.SendToBack();
        }

        private void BtnIssueOK_Click(object sender, EventArgs e)
        {
            Double RejectionQty = Convert.ToDouble(TxtInspQty.Text) - Convert.ToDouble(TxtAccQty.Text) ;
            TxtRejQty.Text = RejectionQty.ToString();
        }

        private void TxtPendingGrn_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtPendingGrn.Text), e);
        }

        private void TxtAccQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                DataTable dta = new DataTable();
                string slapllicable = "";
                dta = BL.SelectSuppInsp("ItemSlApplication", "", TxtItemCode.Text);
                if (dta.Rows.Count > 0)
                {
                    slapllicable = dta.Rows[0]["SerialNoApplicable"].ToString();
                }
                if (slapllicable == "Yes")
                {
                    e.Handled = true;
                }
                else
                {
                    SW.SWNumeric(Convert.ToString(TxtAccQty.Text), e);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

      
      

        private void TxtInspQty_TextChanged(object sender, EventArgs e)
        {
            if (TxtInspQty.Text != "")
            {
                if (Convert.ToDouble(TxtInspQty.Text) > 0)
                {
                    TxtAccQty.Text = TxtInspQty.Text;
                  
                    TxtReworkQty.Text = "0";
                    TxtReturnParty.Text = "0";
                    TxtRejQty.Text = "0";
                }
            }
        }

        private void TxtAccQty_Validated(object sender, EventArgs e)
        {
            if (TxtAccQty.Text != "")
            {
                digit();
                //Double DeviationSum = 0;
                if (TxtAccQty.Text != "")
                {
                    if (Convert.ToDouble(TxtAccQty.Text) > Convert.ToDouble(TxtInspQty.Text))
                    {
                        MessageBox.Show("Approved Qty Should not Greater then Conditional Accepted Qty ", SW.strCompanyName);
                        TxtAccQty.Text = "0";
                        TxtRejQty.Text = "0";
                        
                    }
                }
            }

        }

        private void TxtReturnParty_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtReturnParty.Text), e);
        }

        private void TxtReturnParty_Validated(object sender, EventArgs e)
        {
            if (TxtReturnParty.Text != "")
            {
                digit();
                Double Rework = 0;
                if (TxtPartyType.Text != "")
                {
                    if (TxtPartyType.Text == "Subcontractor")
                    {

                        if (TxtReworkQty.Text != "")
                        {
                            if (Convert.ToDouble(TxtRejQty.Text) >= Convert.ToDouble(TxtReworkQty.Text))
                            {
                                Rework = Convert.ToDouble(TxtRejQty.Text) - Convert.ToDouble(TxtReworkQty.Text);
                                if (Convert.ToDouble(TxtReturnParty.Text) > Rework)
                                {
                                    MessageBox.Show("Scrap Should not Greater Then Rejection Qty : Balance Rejection Qty is - '" + Rework + "'", SW.strCompanyName);
                                    TxtReturnParty.Text = Math.Round(Rework, 2).ToString();
                                }
                            }
                            else
                            {
                                MessageBox.Show("Scrap Should not Greater Then Rejection Qty", SW.strCompanyName);
                                TxtReturnParty.Text = "0";
                            }
                        }
                        else
                        {
                            if (Convert.ToDouble(TxtReturnParty.Text) > Convert.ToDouble(TxtRejQty.Text))
                            {
                                MessageBox.Show("Scrap Should not Greater Then Rejection Qty :Rejection Qty is - '" + TxtRejQty.Text + "'", SW.strCompanyName);
                                TxtReturnParty.Text = TxtRejQty.Text;
                            }
                        }
                    }
                    else
                    {
                        if (TxtReworkQty.Text != "")
                        {
                            if (Convert.ToDouble(TxtRejQty.Text) >= Convert.ToDouble(TxtReworkQty.Text))
                            {
                                Rework = Convert.ToDouble(TxtRejQty.Text) - Convert.ToDouble(TxtReworkQty.Text);
                                if (Convert.ToDouble(TxtReturnParty.Text) > Rework)
                                {
                                    MessageBox.Show("ReturnTo Party Qty Should not Greater Then Rejection Qty : Balance Rejection Qty is - '" + Rework + "'", SW.strCompanyName);
                                    TxtReturnParty.Text = Math.Round(Rework, 2).ToString();
                                }
                            }
                            else
                            {
                                MessageBox.Show("ReturnTo Party Qty  Should not Greater Then Rejection Qty", SW.strCompanyName);
                                TxtReturnParty.Text = "0";
                            }
                        }
                        else
                        {
                            if (Convert.ToDouble(TxtReturnParty.Text) > Convert.ToDouble(TxtRejQty.Text))
                            {
                                MessageBox.Show("ReturnTo Party Qty  Should not Greater Then Rejection Qty :Rejection Qty is - '" + TxtRejQty.Text + "'", SW.strCompanyName);
                                TxtReturnParty.Text = TxtRejQty.Text;
                            }
                        }
                    }
                }
            }
        }

        private void TxtReworkQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtReworkQty.Text), e);
        }

        private void TxtReworkQty_Validated(object sender, EventArgs e)
        {
            if (TxtReworkQty.Text != "")
            {
                digit();
                Double ReturnParty = 0;
                if (TxtReturnParty.Text != "")
                {
                    if (Convert.ToDouble(TxtRejQty.Text) >= Convert.ToDouble(TxtReworkQty.Text))
                    {
                        ReturnParty = Convert.ToDouble(TxtRejQty.Text) - Convert.ToDouble(TxtReturnParty.Text);

                        if (Convert.ToDouble(TxtReworkQty.Text) > ReturnParty)
                        {
                            MessageBox.Show("Rework Qty Should not Greater Then Rejection Qty : Rejection Qty is - '" + ReturnParty + "'", SW.strCompanyName);
                            TxtReworkQty.Text = Math.Round(ReturnParty,2).ToString();
                        }
                    }
                    else
                    {
                        MessageBox.Show("Rework Qty Should not Greater Then Rejection Qty", SW.strCompanyName);
                        TxtReworkQty.Text = "0";
                    }
                }
                else
                {
                    if (Convert.ToDouble(TxtReworkQty.Text) > Convert.ToDouble(TxtRejQty.Text))
                    {
                        MessageBox.Show("Rework Qty Should not Greater Then Rejection Qty :Rejection Qty is - '" + TxtRejQty.Text + "'", SW.strCompanyName);
                        TxtReworkQty.Text = TxtRejQty.Text;
                    }
                    TxtReturnParty.Text = Math.Round((Convert.ToDouble(TxtRejQty.Text) - Convert.ToDouble(TxtReworkQty.Text)),2).ToString();
                }
            }
        }

        private void BtnAcptReason_Click(object sender, EventArgs e)
        {
            if (float.Parse(TxtAccQty.Text.Trim()) > 0)
            {
               PnlAcceptQty.Visible = true;
                PnlAcceptQty.BringToFront();
             
                TxtAcptQty.Text = TxtAccQty.Text;
                TxtAcptGRNNo.Text = TxtGrnNo.Text;
                TxtAcptGRNDt.Text = TxtGrnDate.Text;
                TxtAcptInspNo.Text = TxtInspNo.Text;
                TxtAcptInspDt.Text = TxtInspDate.Text;
                GrdAcceptReason.Rows[0].Cells[0].Selected = true;
                GrdAcceptReason.CurrentCell = GrdAcceptReason.Rows[0].Cells[0];
            }
            if (DtData1.Rows.Count >= 1)
            {
                FillInnerGrid(DtData1, "DtData1");
            }
        }

       

        private void GrdAcceptReason_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdAcceptReason);
        }

        private void BtnRewrk_Click(object sender, EventArgs e)
        {
            if (TxtReworkQty.Text != "")
            {
                if (float.Parse(TxtReworkQty.Text.Trim()) > 0)
                {

                    PnlReworkQty.Visible = true;
                    PnlReworkQty.BringToFront();
                    TxtReworkResQty.Text = TxtReworkQty.Text;
                    TxtReworkGrnNo.Text = TxtGrnNo.Text;
                    TxtReworkGrnDt.Text = TxtGrnDate.Text;
                    TxtReworkInspNo.Text = TxtInspNo.Text;
                    TxtReworkInspDt.Text = TxtInspDate.Text;
                    GrdReworkReason.Rows[0].Cells[0].Selected = true;
                    GrdReworkReason.CurrentCell = GrdReworkReason.Rows[0].Cells[0];
                }
                if (DTReworkData.Rows.Count >= 1)
                {
                    FillReworkInnerGrid(DTReworkData, "DtReworkData");
                }
            }
        }

        private void GrdCondReason_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdCondReason);
        }

        private void BtnCondOk_Click(object sender, EventArgs e)
        {
            try
            {
              //  InnerCondAcptDataDel(DTCondAcptData);
                Double qty = Convert.ToDouble(TxtCondQty.Text);
                Double count = 0.0;
                Double a = 0.0;
                for (int i = 0; i < GrdCondReason.Rows.Count - 1; i++)
                {
                    count = Convert.ToDouble(GrdCondReason.Rows[i].Cells[2].Value);
                    a = a + count;
                }
                for (int i = 0; i < GrdCondReason.RowCount - 1; i++)
                {
                    if (Convert.ToString(GrdCondReason.Rows[i].Cells[0].Value) == "" || Convert.ToString(GrdCondReason.Rows[i].Cells[0].Value) == null)
                    {
                        MessageBox.Show("Reason Code should not be empty", SW.strCompanyName);
                        GrdCondReason.Rows[i].Cells[2].Value = 0.00;
                        GrdCondReason.Rows.Clear();
                        goto Skip;
                    }
                    else
                    {
                        if (qty != a)
                        {
                            MessageBox.Show("Total Quantity mismatch with Condition Accepted Quantity::" + qty, SW.strCompanyName);
                            return;
                        }
                    }
                }

                for (int i = 0; i < GrdCondReason.RowCount - 1; i++)
                {
                    String com = TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text;
                    DRowCondAcpt = DTCondAcptData.NewRow();
                    DRowCondAcpt["CondAcptINSPNO"] = Convert.ToString(com);
                    DRowCondAcpt["CondAcptSLNO"] = Convert.ToInt32(i + 1);
                    DRowCondAcpt["CondAcptREASONCODE"] = Convert.ToString(GrdCondReason.Rows[i].Cells[0].Value);
                    DRowCondAcpt["CondAcptQTY"] = Convert.ToString(GrdCondReason.Rows[i].Cells[2].Value);
                    DTCondAcptData.Rows.Add(DRowCondAcpt);
                    DTCondAcptAllocate = DTCondAcptData;
                }

                PnlCondAcptQty.Visible = false;
                PnlCondAcptQty.SendToBack();

            Skip:
                return;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void BtnCondCancel_Click(object sender, EventArgs e)
        {
            PnlCondAcptQty.Visible = false;
            PnlCondAcptQty.SendToBack();
            GrdCondReason.Rows.Clear();
        }

        private void BtnAcceptOK_Click(object sender, EventArgs e)
        {
            try
            {
                InnerAcptDataDel(DTAcptData);
                Double qty = Convert.ToDouble(TxtAccQty.Text);
                Double count = 0.0;
                Double a = 0.0;
                for (int i = 0; i < GrdAcceptReason.Rows.Count - 1; i++)
                {
                    count = Convert.ToDouble(GrdAcceptReason.Rows[i].Cells[2].Value);
                    a = a + count;
                }
                for (int i = 0; i < GrdAcceptReason.RowCount - 1; i++)
                {
                    if (Convert.ToString(GrdAcceptReason.Rows[i].Cells[0].Value) == "" || Convert.ToString(GrdAcceptReason.Rows[i].Cells[0].Value) == null)
                    {
                        MessageBox.Show("Reason Code should not be empty", SW.strCompanyName);
                        GrdAcceptReason.Rows[i].Cells[2].Value = 0.00;
                        GrdAcceptReason.Rows.Clear();
                        goto Skip;
                    }
                    else
                    {
                        if (qty != a)
                        {
                            MessageBox.Show("Total Quantity mismatch with Rejected Quantity::" + qty, SW.strCompanyName);
                            return;
                        }
                    }
                }

                for (int i = 0; i < GrdAcceptReason.RowCount - 1; i++)
                {
                    String com = TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text;
                    DRowAcpt = DTAcptData.NewRow();
                    DRowAcpt["AcptINSPNO"] = Convert.ToString(com);
                    DRowAcpt["AcptSLNO"] = Convert.ToInt32(i + 1);
                    DRowAcpt["AcptREASONCODE"] = Convert.ToString(GrdAcceptReason.Rows[i].Cells[0].Value);
                    DRowAcpt["AcptQTY"] = Convert.ToString(GrdAcceptReason.Rows[i].Cells[2].Value);
                    DTAcptData.Rows.Add(DRowAcpt);
                    DTAcptAllocate = DTAcptData;
                }
                PnlAcceptQty.Visible = false;
                PnlAcceptQty.SendToBack();
            Skip:
                return;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }

        }

        private void BtnAcceptCancel_Click(object sender, EventArgs e)
        {
            PnlAcceptQty.Visible = false;
            PnlAcceptQty.SendToBack();
            GrdAcceptReason.Rows.Clear();
        }

        private void TxtAccQty_TextChanged(object sender, EventArgs e)
        {
            if (TxtAccQty.Text != "")
            {
                //if (Convert.ToDouble(TxtAccQty.Text) > 0)
                //{
                    TxtRejQty.Text = Math.Round((Convert.ToDouble(TxtInspQty.Text) - Convert.ToDouble(TxtAccQty.Text)), 2).ToString();
                //}
            }
        }

        private void TxtCondAcptQty_Validated(object sender, EventArgs e)
        {
            
                digit();
                Double AccQty = 0;
               
        }

        private void TxtReworkQty_TextChanged(object sender, EventArgs e)
        {
           if (TxtPartyType.Text != "")
            {
              
                    if (TxtReworkQty.Text != "")
                    {
                        if (Convert.ToDouble(TxtReworkQty.Text) > 0)
                        {
                            BtnRewrk.Enabled = true;
                            TxtReturnParty.Text = Math.Round((Convert.ToDouble(TxtRejQty.Text) - Convert.ToDouble(TxtReworkQty.Text)), 2).ToString();
                        }
                        else
                        {
                            BtnRewrk.Enabled = false;
                            if (TxtRejQty.Text != "")
                            {
                                TxtReturnParty.Text = Math.Round((Convert.ToDouble(TxtRejQty.Text) - Convert.ToDouble(TxtReworkQty.Text)), 2).ToString();
                            }
                            DTReworkData.Rows.Clear();
                        }
                    }
               
            }
        }

        private void BtnReworkOk_Click(object sender, EventArgs e)
        {
            try
            {
                InnerReworkDataDel(DTReworkData);
                Double qty = Convert.ToDouble(TxtReworkQty.Text);
                Double count = 0.0;
                Double a = 0.0;
                for (int i = 0; i < GrdReworkReason.Rows.Count - 1; i++)
                {
                    count = Convert.ToDouble(GrdReworkReason.Rows[i].Cells[2].Value);
                    a = a + count;
                }
                for (int i = 0; i < GrdReworkReason.RowCount - 1; i++)
                {
                    if (Convert.ToString(GrdReworkReason.Rows[i].Cells[0].Value) == "" || Convert.ToString(GrdReworkReason.Rows[i].Cells[0].Value) == null)
                    {
                        MessageBox.Show("Reason Code should not be empty", SW.strCompanyName);
                        GrdReworkReason.Rows[i].Cells[2].Value = 0.00;
                        GrdReworkReason.Rows.Clear();
                        goto Skip;
                    }
                    else
                    {
                        if (qty != a)
                        {
                            MessageBox.Show("Total Quantity mismatch with Rework Quantity::" + qty, SW.strCompanyName);
                            return;
                        }
                    }
                }

                for (int i = 0; i < GrdReworkReason.RowCount - 1; i++)
                {
                    String com = TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text;
                    DRowRework = DTReworkData.NewRow();
                    DRowRework["ReworkAppNo"] = Convert.ToString(com);
                    DRowRework["ReworkSLNO"] = Convert.ToInt32(i + 1);
                    DRowRework["ReworkREASONCODE"] = Convert.ToString(GrdReworkReason.Rows[i].Cells[0].Value);
                    DRowRework["ReworkQTY"] = Convert.ToString(GrdReworkReason.Rows[i].Cells[2].Value);
                    DTReworkData.Rows.Add(DRowRework);
                    DTReworkAllocate = DTReworkData;
                }

                PnlReworkQty.Visible = false;
                PnlReworkQty.SendToBack();
            Skip:
                return;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }

        }

        private void BtnReworkCancel_Click(object sender, EventArgs e)
        {
            PnlReworkQty.Visible = false;
            PnlReworkQty.SendToBack();
            GrdReworkReason.Rows.Clear();
        }

        private void GrdReworkReason_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdReworkReason, 0, 13);
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdReworkReason.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("ReworkREASON");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ConditionQtyApp");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                if (e.KeyCode == Keys.F2)
                {
                    String REASONCODE;
                    REASONCODE = Convert.ToString(GrdReworkReason.CurrentRow.Cells[0].Value);
                    SW.STRowDelete(GrdReworkReason);
                    InnerReworkDataDelF2(DTReworkData, REASONCODE);
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdReworkReason.Rows.Insert(GrdReworkReason.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdReworkReason);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void GrdReworkReason_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdReworkReason.CurrentCell.ColumnIndex == 0)
                {
                    LblRWF1.Visible = false;
                }
                if (GrdReworkReason.RowCount > 1)
                {
                    LblRWF3.Visible = true;
                }
                else
                {
                    LblRWF3.Visible = false;
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }

        }

        private void GrdReworkReason_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdReworkReason.CurrentCell.ColumnIndex == 0)
                {
                    LblRWF1.Visible = true;
                }
                if (GrdReworkReason.RowCount > 1)
                {
                    LblRWF2.Visible = true;
                }
                else
                {
                    LblRWF2.Visible = false;
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }

        }

        private void GrdReworkReason_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdReworkReason.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("ReworkREASON");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ConditionQtyApp");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdCondReason_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdCondReason, 0, 13);
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdCondReason.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("CondAcptREASON");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ConditionQtyApp");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                if (e.KeyCode == Keys.F2)
                {
                    String REASONCODE;
                    REASONCODE = Convert.ToString(GrdCondReason.CurrentRow.Cells[0].Value);
                    SW.STRowDelete(GrdCondReason);
                   // InnerCondAcptDataDelF2(DTCondAcptData, REASONCODE);
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdCondReason.Rows.Insert(GrdCondReason.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdCondReason);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdCondReason_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdCondReason.CurrentCell.ColumnIndex == 0)
                {
                    LBLCondF1.Visible = false;
                }
                if (GrdCondReason.RowCount > 1)
                {
                    LblCondF3.Visible = true;
                }
                else
                {
                    LblCondF3.Visible = false;
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }

        }

        private void GrdCondReason_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdCondReason.CurrentCell.ColumnIndex == 0)
                {
                    LBLCondF1.Visible = true;
                }
                if (GrdCondReason.RowCount > 1)
                {
                    LblCondF2.Visible = true;
                }
                else
                {
                    LblCondF2.Visible = false;
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }

        }

        private void GrdCondReason_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdCondReason.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("CondAcptREASON");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ConditionQtyApp");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdAcceptReason_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdAcceptReason, 0, 13);
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdAcceptReason.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("REASON");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ConditionQtyApp");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                if (e.KeyCode == Keys.F2)
                {
                    String REASONCODE;
                    REASONCODE = Convert.ToString(GrdAcceptReason.CurrentRow.Cells[0].Value);
                    SW.STRowDelete(GrdAcceptReason);
                    InnerAcptDataDelF2(DtData1, REASONCODE);
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                GrdAcceptReason.Rows.Insert(GrdAcceptReason.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdAcceptReason);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtReturnParty_TextChanged(object sender, EventArgs e)
        {
            if (TxtPartyType.Text != "")
            {
               
                    if (TxtReturnParty.Text != "")
                    {
                        if (Convert.ToDouble(TxtReturnParty.Text) > 0)
                        {
                            BtnRejReason.Enabled = true;
                            TxtReworkQty.Text = Math.Round((Convert.ToDouble(TxtRejQty.Text) - Convert.ToDouble(TxtReturnParty.Text)), 2).ToString();
                        }
                        else
                        {
                            BtnRejReason.Enabled = false;
                            if (TxtRejQty.Text != "")
                            {
                                TxtReworkQty.Text = Math.Round((Convert.ToDouble(TxtRejQty.Text) - Convert.ToDouble(TxtReturnParty.Text)), 2).ToString();
                            }
                            DtData1.Rows.Clear();
                        }
                    }
           
            }
        }

        private bool ChkInnerReasonQty()
        {
            bool ChkQty = true;

            if (Convert.ToDouble(TxtReworkQty.Text) > 0)
            {
                if (DTReworkData.Rows.Count > 0)
                {
                    ChkQty = true;
                }
                else
                {
                    ChkQty = false;
                    if (MessageBox.Show("Rework Quantity Reason Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK) == DialogResult.OK)
                    {
                        PnlReworkQty.Visible = true;
                        PnlReworkQty.BringToFront();
                        TxtReworkResQty.Text = TxtReworkQty.Text;
                        TxtReworkGrnNo.Text = TxtGrnNo.Text;
                        TxtReworkGrnDt.Text = TxtGrnDate.Text;
                        TxtReworkInspNo.Text = TxtInspNo.Text;
                        TxtReworkInspDt.Text = TxtInspDate.Text;
                        GrdReworkReason.Rows[0].Cells[0].Selected = true;
                        GrdReworkReason.CurrentCell = GrdReworkReason.Rows[0].Cells[0];
                    }
                    return ChkQty;
                }
            }
            if (Convert.ToDouble(TxtReturnParty.Text) > 0)
            {
                if (DtData1.Rows.Count > 0)
                {
                    ChkQty = true;
                }
                else
                {
                    if (TxtPartyType.Text == "Supplier")
                    {
                        ChkQty = false;
                        if (MessageBox.Show("Return To Party Quantity Reason Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK) == DialogResult.OK)
                        {
                            GrbReason.Visible = true;
                            TxtInnRejQty.Text = TxtReturnParty.Text;
                            TxtInnGrnNo.Text = TxtGrnNo.Text;
                            txtInnGrnDt.Text = TxtGrnDate.Text;
                            TxtInnInsNo.Text = TxtInspNo.Text;
                            TxtInnInsDt.Text = TxtInspDate.Text;
                            GrdRejReason.Rows[0].Cells[0].Selected = true;
                            GrdRejReason.CurrentCell = GrdRejReason.Rows[0].Cells[0];
                            GrbReason.BringToFront();
                        }
                        return ChkQty;
                    }
                    else
                    {
                        ChkQty = false;
                        if (MessageBox.Show("Scarp Quantity Reason Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK) == DialogResult.OK)
                        {
                            GrbReason.Visible = true;
                            TxtInnRejQty.Text = TxtReturnParty.Text;
                            TxtInnGrnNo.Text = TxtGrnNo.Text;
                            txtInnGrnDt.Text = TxtGrnDate.Text;
                            TxtInnInsNo.Text = TxtInspNo.Text;
                            TxtInnInsDt.Text = TxtInspDate.Text;
                            GrdRejReason.Rows[0].Cells[0].Selected = true;
                            GrdRejReason.CurrentCell = GrdRejReason.Rows[0].Cells[0];
                            GrbReason.BringToFront();
                        }
                        return ChkQty;
                    }
                    
                }
            }


            return ChkQty;
        }

        private void TxtInspDate_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtGrpName_Leave(object sender, EventArgs e)
        {
           
        }

        private void TxtGrpName_Enter(object sender, EventArgs e)
        {
           
        }

        private void TxtsItemName_Leave(object sender, EventArgs e)
        {
           
        }

        private void TxtsItemName_Enter(object sender, EventArgs e)
        {
            
        }

        private void TxtGrpName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("selectGroup");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ConditionQtyApp");
                FrmV.Show(this);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtGrpName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("selectGroup");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ConditionQtyApp");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtGrpName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                Callsearch("selectGroup");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ConditionQtyApp");
                FrmV.Show(this);
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtsItemName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("selectItem");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ConditionQtyApp");
                FrmV.Show(this);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtsItemName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("selectItem");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ConditionQtyApp");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtsItemName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                Callsearch("selectItem");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ConditionQtyApp");
                FrmV.Show(this);
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtGrpName_TextChanged(object sender, EventArgs e)
        {
            if (TxtsItemName.Text == "")
            {
                DataTable DTPndGRn1 = new DataTable();
                DataTable DTPnd= new DataTable();

                DTPndGRn1 = BL.GetConAccQtyAppDelete("FillPendingGroup", TxtLocationCode.Text, TxtGrpCode.Text, TxtSItemCode.Text, "", "", "", "", "", "", "");
               

                GrdPndGRN.Rows.Clear();
              
                for (int i = 0; i < DTPndGRn1.Rows.Count; i++)
                {
                    GrdPndGRN.Rows.Add();
                    GrdPndGRN.Rows[i].Cells["PartyType"].Value = DTPndGRn1.Rows[i]["Type"].ToString();
                    GrdPndGRN.Rows[i].Cells[1].Value = DTPndGRn1.Rows[i]["inspno"].ToString();
                    GrdPndGRN.Rows[i].Cells["PartyCode"].Value = DTPndGRn1.Rows[i]["PartyCode"].ToString();
                    GrdPndGRN.Rows[i].Cells["PartyName"].Value = DTPndGRn1.Rows[i]["PartyName"].ToString();
                    GrdPndGRN.Rows[i].Cells["Grn"].Value = DTPndGRn1.Rows[i]["GrnNo"].ToString();
                    GrdPndGRN.Rows[i].Cells["GrnDate"].Value = Convert.ToDateTime(DTPndGRn1.Rows[i]["GRNDt"]).ToString("dd/MM/yyyy");
                    GrdPndGRN.Rows[i].Cells["SubGroup"].Value = DTPndGRn1.Rows[i]["SubGroup"].ToString();
                    GrdPndGRN.Rows[i].Cells["PartCode"].Value = DTPndGRn1.Rows[i]["ItemCode"].ToString();
                    GrdPndGRN.Rows[i].Cells["PartName"].Value = DTPndGRn1.Rows[i]["ItemName"].ToString();
                    GrdPndGRN.Rows[i].Cells["GrnQty"].Value = DTPndGRn1.Rows[i]["GrnQty"].ToString();
                    GrdPndGRN.Rows[i].Cells["PendingQty"].Value = DTPndGRn1.Rows[i]["PndQty"].ToString();
                }
               
            }
            else
            {
                DataTable DTPndGRn = new DataTable();
                DataTable DTPnd = new DataTable();
              
               
                    DTPndGRn = BL.GetConAccQtyAppDelete("FillPendingGroupItem", TxtLocationCode.Text, TxtGrpCode.Text, TxtSItemCode.Text, "", "", "", "", "", "", "");
                

                GrdPndGRN.Rows.Clear();
                for (int i = 0; i < DTPndGRn.Rows.Count; i++)
                {
                    GrdPndGRN.Rows.Add();
                    GrdPndGRN.Rows[i].Cells["PartyType"].Value = DTPndGRn.Rows[i]["Type"].ToString();
                    GrdPndGRN.Rows[i].Cells[1].Value = DTPndGRn.Rows[i]["inspno"].ToString();
                    GrdPndGRN.Rows[i].Cells["PartyCode"].Value = DTPndGRn.Rows[i]["PartyCode"].ToString();
                    GrdPndGRN.Rows[i].Cells["PartyName"].Value = DTPndGRn.Rows[i]["PartyName"].ToString();
                    GrdPndGRN.Rows[i].Cells["Grn"].Value = DTPndGRn.Rows[i]["GrnNo"].ToString();
                    GrdPndGRN.Rows[i].Cells["GrnDate"].Value = Convert.ToDateTime(DTPndGRn.Rows[i]["GRNDt"]).ToString("dd/MM/yyyy");
                    GrdPndGRN.Rows[i].Cells["SubGroup"].Value = DTPndGRn.Rows[i]["SubGroup"].ToString();
                    GrdPndGRN.Rows[i].Cells["PartCode"].Value = DTPndGRn.Rows[i]["ItemCode"].ToString();
                    GrdPndGRN.Rows[i].Cells["PartName"].Value = DTPndGRn.Rows[i]["ItemName"].ToString();
                    GrdPndGRN.Rows[i].Cells["GrnQty"].Value = DTPndGRn.Rows[i]["GrnQty"].ToString();
                    GrdPndGRN.Rows[i].Cells["PendingQty"].Value = DTPndGRn.Rows[i]["PndQty"].ToString();
                   


                }
                
            }
        }

        private void TxtsItemName_TextChanged(object sender, EventArgs e)
        {
            if (TxtGrpName.Text == "")
            {
                DataTable DTPndGRn = new DataTable();
                DataTable DTPnd = new DataTable();
               
              
                  DTPndGRn = BL.GetConAccQtyAppDelete("FillPendingItem", TxtLocationCode.Text, TxtGrpCode.Text, TxtSItemCode.Text, "", "", "", "", "", "", "");
             
                GrdPndGRN.Rows.Clear();
                TxtGrpName.Text = "";
                for (int i = 0; i < DTPndGRn.Rows.Count; i++)
                {
                    GrdPndGRN.Rows.Add();
                    GrdPndGRN.Rows[i].Cells["PartyType"].Value = DTPndGRn.Rows[i]["Type"].ToString();
                    GrdPndGRN.Rows[i].Cells[1].Value = DTPndGRn.Rows[i]["inspno"].ToString();
                    GrdPndGRN.Rows[i].Cells["PartyCode"].Value = DTPndGRn.Rows[i]["PartyCode"].ToString();
                    GrdPndGRN.Rows[i].Cells["PartyName"].Value = DTPndGRn.Rows[i]["PartyName"].ToString();
                    GrdPndGRN.Rows[i].Cells["Grn"].Value = DTPndGRn.Rows[i]["GrnNo"].ToString();
                    GrdPndGRN.Rows[i].Cells["GrnDate"].Value = Convert.ToDateTime(DTPndGRn.Rows[i]["GRNDt"]).ToString("dd/MM/yyyy");
                    GrdPndGRN.Rows[i].Cells["SubGroup"].Value = DTPndGRn.Rows[i]["SubGroup"].ToString();
                    GrdPndGRN.Rows[i].Cells["PartCode"].Value = DTPndGRn.Rows[i]["ItemCode"].ToString();
                    GrdPndGRN.Rows[i].Cells["PartName"].Value = DTPndGRn.Rows[i]["ItemName"].ToString();
                    GrdPndGRN.Rows[i].Cells["GrnQty"].Value = DTPndGRn.Rows[i]["GrnQty"].ToString();
                    GrdPndGRN.Rows[i].Cells["PendingQty"].Value = DTPndGRn.Rows[i]["PndQty"].ToString();
                   
                   }
                
            }
            else
            {
                DataTable DTPndGRn = new DataTable();
                DataTable DTPnd = new DataTable();
              
                 DTPndGRn = BL.GetConAccQtyAppDelete("FillPendingGroupItem", TxtLocationCode.Text, TxtGrpCode.Text, TxtSItemCode.Text, "", "", "", "", "", "", "");
               

                GrdPndGRN.Rows.Clear();
                for (int i = 0; i < DTPndGRn.Rows.Count; i++)
                {
                    GrdPndGRN.Rows.Add();
                    GrdPndGRN.Rows[i].Cells["PartyType"].Value = DTPndGRn.Rows[i]["Type"].ToString();
                    GrdPndGRN.Rows[i].Cells[1].Value = DTPndGRn.Rows[i]["inspno"].ToString();
                    GrdPndGRN.Rows[i].Cells["PartyCode"].Value = DTPndGRn.Rows[i]["PartyCode"].ToString();
                    GrdPndGRN.Rows[i].Cells["PartyName"].Value = DTPndGRn.Rows[i]["PartyName"].ToString();
                    GrdPndGRN.Rows[i].Cells["Grn"].Value = DTPndGRn.Rows[i]["GrnNo"].ToString();
                    GrdPndGRN.Rows[i].Cells["GrnDate"].Value = Convert.ToDateTime(DTPndGRn.Rows[i]["GRNDt"]).ToString("dd/MM/yyyy");
                    GrdPndGRN.Rows[i].Cells["SubGroup"].Value = DTPndGRn.Rows[i]["SubGroup"].ToString();
                    GrdPndGRN.Rows[i].Cells["PartCode"].Value = DTPndGRn.Rows[i]["ItemCode"].ToString();
                    GrdPndGRN.Rows[i].Cells["PartName"].Value = DTPndGRn.Rows[i]["ItemName"].ToString();
                    GrdPndGRN.Rows[i].Cells["GrnQty"].Value = DTPndGRn.Rows[i]["GrnQty"].ToString();
                    GrdPndGRN.Rows[i].Cells["PendingQty"].Value = DTPndGRn.Rows[i]["PndQty"].ToString();
                }
               
            }
        }
        private void SFill()
        {
            try
            {
                
                    DataTable dt = new DataTable();
                    dt = BL.GetConAccQtyAppDelete("TextChanged", TxtInsp1.Text, "", "", txtGrn1.Text, txtSupplier1.Text, txtItem1.Text, TxtFrom.Text, TxtTo.Text, txtLocation1.Text, MdlAuto.StrAccYear);
                    GrdRecp1.DataSource = dt;
                    //int rows = dt.Rows.Count;
                    //GrdRecp1.Rows.Clear();
                    //for (int i = 0; i < rows; i++)
                    //{
                    //    GrdRecp1.Rows.Add();
                    //    GrdRecp1.Rows[i].Cells[0].Value = dt.Rows[i]["InspNo"].ToString();
                    //    GrdRecp1.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["InspDt"]).ToString("dd/MM/yyyy");
                    //    GrdRecp1.Rows[i].Cells[2].Value = dt.Rows[i]["SuppCode"].ToString();
                    //    GrdRecp1.Rows[i].Cells[3].Value = SW.SWGet_Name("PartyName", "Tbl_VendorHd", "PartyCode", Convert.ToString(GrdRecp1.Rows[i].Cells[2].Value));
                    //    GrdRecp1.Rows[i].Cells[4].Value = dt.Rows[i]["GRNNo"].ToString();
                    //    GrdRecp1.Rows[i].Cells[5].Value = dt.Rows[i]["ItemCode"].ToString();
                    //    GrdRecp1.Rows[i].Cells[6].Value = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdRecp1.Rows[i].Cells[5].Value));
                    //}
                }
           
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            Emp();
            SFill();
            Emp1();
        }
         private void Emp()
    {
        if (txtItem1.Text == "Press F1 For Help")
        {
            txtItem1.Text = "";
        }
        if (txtSupplier1.Text == "Press F1 For Help")
        {
            txtSupplier1.Text = "";
        }
        if (TxtInsp1.Text == "Press F1 For Help")
        {
            TxtInsp1.Text = "";
        }
        if (txtGrn1.Text == "Press F1 For Help")
        {
            txtGrn1.Text = "";
        }
        if (txtLocation1.Text == "Press F1 For Help")
        {
            txtLocation1.Text = "";
        }
    }

         private void Emp1()
         {
             if (txtItem1.Text == "")
             {
                 txtItem1.ForeColor = Color.Gray;
                 txtItem1.Text = "Press F1 For Help";
                 this.txtItem1.Leave += new System.EventHandler(this.txtItem1_Leave);
                 this.txtItem1.Enter += new System.EventHandler(this.txtItem1_Enter);

             }
             if (txtSupplier1.Text == "")
             {
                 txtSupplier1.ForeColor = Color.Gray;
                 txtSupplier1.Text = "Press F1 For Help";
                 this.txtSupplier1.Leave += new System.EventHandler(this.txtSupplier1_Leave);
                 this.txtSupplier1.Enter += new System.EventHandler(this.txtSupplier1_Enter);

             }
             if (TxtInsp1.Text == "")
             {
                 TxtInsp1.ForeColor = Color.Gray;
                 TxtInsp1.Text = "Press F1 For Help";
                 this.TxtInsp1.Leave += new System.EventHandler(this.TxtInsp1_Leave);
                 this.TxtInsp1.Enter += new System.EventHandler(this.TxtInsp1_Enter);
             }

             if (txtGrn1.Text == "")
             {
                 txtGrn1.ForeColor = Color.Gray;
                 txtGrn1.Text = "Press F1 For Help";
                 this.txtGrn1.Leave += new System.EventHandler(this.txtGrn1_Leave);
                 this.txtGrn1.Enter += new System.EventHandler(this.txtGrn1_Enter);
             }
             if (txtLocation1.Text == "")
             {
                 txtLocation1.ForeColor = Color.Gray;
                 txtLocation1.Text = "Press F1 For Help";
                 this.txtLocation1.Leave += new System.EventHandler(this.txtLocation1_Leave);
                 this.txtLocation1.Enter += new System.EventHandler(this.txtLocation1_Enter);
             }
         }

         private void txtGrn1_DoubleClick(object sender, EventArgs e)
         {
             try
             {
                 Callsearch("Grn1");
                 SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ConditionQtyApp");
                 FrmV.Show(this);
             }
             catch (Exception Ex)
             {
                 MessageBox.Show(Ex.Message.ToString());
             }
         }

         private void txtGrn1_KeyPress(object sender, KeyPressEventArgs e)
         {
             try
             {

                 if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                 {
                     Callsearch("Grn1");
                     SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ConditionQtyApp");
                     FrmV.Show(this);
                     e.Handled = true;
                 }
                 txtGrn1.Clear();
             }

             catch (Exception ex)
             {
                 MessageBox.Show(ex.Message.ToString());
             }
         }

         private void txtGrn1_KeyDown(object sender, KeyEventArgs e)
         {
             try
             {
                 int keyCode = (int)Keys.F1;

                 if ((int)e.KeyCode == keyCode)
                 {
                     Callsearch("Grn1");
                     SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ConditionQtyApp");
                     FrmV.Show(this);
                 }
                 else
                 {
                     e.SuppressKeyPress = false;
                     e.Handled = true;
                     txtGrn1.Clear();
                 }
                 e.Handled = true;
             }
             catch (Exception Ex)
             {
                 MessageBox.Show(Ex.Message.ToString());
             }
         }

         private void txtGrn1_Enter(object sender, EventArgs e)
         {
             if (txtGrn1.Text == "Press F1 For Help")
             {
                 txtGrn1.Text = "";
                 txtGrn1.ForeColor = Color.Black;
             }
         }

         private void txtGrn1_Leave(object sender, EventArgs e)
         {
             if (txtGrn1.Text.Length == 0)
             {
                 txtGrn1.Text = "Press F1 For Help";
                 txtGrn1.ForeColor = Color.LightGray;
             }
         }

         private void txtItem1_DoubleClick(object sender, EventArgs e)
         {
             try
             {
                 Callsearch("Item1");
                 SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ConditionQtyApp");
                 FrmV.Show(this);
             }
             catch (Exception Ex)
             {
                 MessageBox.Show(Ex.Message.ToString());
             }
         }

         private void txtItem1_Enter(object sender, EventArgs e)
         {
             if (txtItem1.Text == "Press F1 For Help")
             {
                 txtItem1.Text = "";
                 txtItem1.ForeColor = Color.Black;
             }
         }

         private void txtItem1_Leave(object sender, EventArgs e)
         {
             if (txtItem1.Text.Length == 0)
             {
                 txtItem1.Text = "Press F1 For Help";
                 txtItem1.ForeColor = Color.LightGray;
             }
         }

         private void txtItem1_KeyPress(object sender, KeyPressEventArgs e)
         {
             try
             {

                 if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                 {
                     Callsearch("Item1");
                     SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ConditionQtyApp");
                     FrmV.Show(this);
                     e.Handled = true;
                 }
                 txtItem1.Clear();
             }

             catch (Exception ex)
             {
                 MessageBox.Show(ex.Message.ToString());
             }
         }

         private void txtItem1_KeyDown(object sender, KeyEventArgs e)
         {
             try
             {
                 int keyCode = (int)Keys.F1;

                 if ((int)e.KeyCode == keyCode)
                 {
                     Callsearch("Item1");
                     SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ConditionQtyApp");
                     FrmV.Show(this);
                 }
                 else
                 {
                     e.SuppressKeyPress = false;
                     e.Handled = true;
                     txtItem1.Clear();
                 }
                 e.Handled = true;
             }
             catch (Exception Ex)
             {
                 MessageBox.Show(Ex.Message.ToString());
             }
         }

         private void txtSupplier1_DoubleClick(object sender, EventArgs e)
         {
             try
             {
                 Callsearch("Supplier1");
                 SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ConditionQtyApp");
                 FrmV.Show(this);
             }
             catch (Exception Ex)
             {
                 MessageBox.Show(Ex.Message.ToString());
             }
         }

         private void txtSupplier1_Enter(object sender, EventArgs e)
         {
             if (txtSupplier1.Text == "Press F1 For Help")
             {
                 txtSupplier1.Text = "";
                 txtSupplier1.ForeColor = Color.Black;
             }
         }

         private void txtSupplier1_Leave(object sender, EventArgs e)
         {
             if (txtSupplier1.Text.Length == 0)
             {
                 txtSupplier1.Text = "Press F1 For Help";
                 txtSupplier1.ForeColor = Color.LightGray;
             }
         }

         private void txtSupplier1_KeyPress(object sender, KeyPressEventArgs e)
         {
             try
             {

                 if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                 {
                     Callsearch("Supplier1");
                     SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ConditionQtyApp");
                     FrmV.Show(this);
                     e.Handled = true;
                 }
                 txtSupplier1.Clear();
             }

             catch (Exception ex)
             {
                 MessageBox.Show(ex.Message.ToString());
             }
         }

         private void txtSupplier1_KeyDown(object sender, KeyEventArgs e)
         {
             try
             {
                 int keyCode = (int)Keys.F1;

                 if ((int)e.KeyCode == keyCode)
                 {
                     Callsearch("Supplier1");
                     SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ConditionQtyApp");
                     FrmV.Show(this);
                 }
                 else
                 {
                     e.SuppressKeyPress = false;
                     e.Handled = true;
                     txtSupplier1.Clear();
                 }
                 e.Handled = true;
             }
             catch (Exception Ex)
             {
                 MessageBox.Show(Ex.Message.ToString());
             }
         }

         private void Dtp5_ValueChanged(object sender, EventArgs e)
         {
             try

             {
                 if (Dtp5.Text != "")
                 {
                     TxtFrom.Text = Convert.ToDateTime(Dtp5.Text).ToString("dd/MM/yyyy");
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

         private void Dtp5_Validated(object sender, EventArgs e)
         {
             try
             {
                 if (TxtFrom.Text != "")
                 {
                     if (TxtTo.Text != "")
                     {
                         if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                         {
                             TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));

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

         private void Dtp6_ValueChanged(object sender, EventArgs e)
         {
             try
             {
                 if (Dtp6.Text != "")
                 {
                     TxtTo.Text = Convert.ToDateTime(Dtp6.Text).ToString("dd/MM/yyyy");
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

         private void Dtp6_Validated(object sender, EventArgs e)
         {
             try
             {
                 if (TxtTo.Text != "")
                 {
                     if (TxtFrom.Text != "")
                     {
                         if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text), "From Date") == false)
                         {
                             TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                             if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                             {
                                 TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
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

         private void label28_Click(object sender, EventArgs e)
         {

         }

         private void txtLocation1_DoubleClick(object sender, EventArgs e)
         {
             try
             {
                 Callsearch("Location1");
                 SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ConditionQtyApp");
                 FrmV.Show(this);
             }
             catch (Exception Ex)
             {
                 MessageBox.Show(Ex.Message.ToString());
             }
         }

         private void txtLocation1_Enter(object sender, EventArgs e)
         {
             if (txtLocation1.Text == "Press F1 For Help")
             {
                 txtLocation1.Text = "";
                 txtLocation1.ForeColor = Color.Black;
             }
         }

         private void txtLocation1_Leave(object sender, EventArgs e)
         {
             if (txtLocation1.Text.Length == 0)
             {
                 txtLocation1.Text = "Press F1 For Help";
                 txtLocation1.ForeColor = Color.LightGray;
             }
         }

         private void txtLocation1_KeyPress(object sender, KeyPressEventArgs e)
         {
              try
             {

                 if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                 {
                     Callsearch("Location1");
                     SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ConditionQtyApp");
                     FrmV.Show(this);
                     e.Handled = true;
                 }
                  txtLocation1.Clear();
             }

             catch (Exception ex)
             {
                 MessageBox.Show(ex.Message.ToString());
             }
         
         }

         private void txtLocation1_KeyDown(object sender, KeyEventArgs e)
         {
             try
             {
                 int keyCode = (int)Keys.F1;

                 if ((int)e.KeyCode == keyCode)
                 {
                     Callsearch("Location1");
                     SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ConditionQtyApp");
                     FrmV.Show(this);
                 }
                 else
                 {
                     e.SuppressKeyPress = false;
                     e.Handled = true;
                     txtLocation1.Clear();
                 }
                 e.Handled = true;
             }
             catch (Exception Ex)
             {
                 MessageBox.Show(Ex.Message.ToString());
             }
         }

         private void TxtSuppCode_TextChanged(object sender, EventArgs e)
         {
             
             DataTable dt1 = new DataTable();
             dt1 = BL.GetConAccQtyAppDelete("Email", TxtSuppCode.Text, "", "", "", "", "", "", "", "", "");
             
             //if (dt1.Rows.Count > 0)
             //{
             //    TxtEmail.Text = dt1.Rows[0]["Email"].ToString();
             //}
         }
        
       
         



         private bool ChkInnerGridRwQty(DataTable DataTab)
         {
            
             Double Schqty = 0, SchDtQty = 0;
             bool StrFlag = true;
             try
             {
                    if (Convert.ToDouble(TxtReworkQty.Text) > 0)
                     {
                         Schqty = Convert.ToDouble(TxtReworkQty.Text);
                         StrFlag = true;
                         int inti = 0;
                         int intj = 0;
                         intj = DataTab.Rows.Count;
                         SchDtQty = 0;
                         int intr = 0;
                         intr = 0;
                         for (inti = 0; inti <= intj - 1; inti++)
                         {
                            
                                 SchDtQty = SchDtQty + Convert.ToDouble(DataTab.Rows[inti]["ReworkQTY"].ToString());
                                 intr += 1;
                         }
                         if (Schqty != SchDtQty)
                         {
                             MessageBox.Show("Rework Quantity and Rework Reason Inner Quantity Mismatch ", SW.strCompanyName);
                             StrFlag = false;
                             goto End;
                         }
                         SchDtQty = 0;
                     }
               
             }
             catch (Exception ex)
             {
                 MessageBox.Show(ex.Message.ToString());
             }
         End:
             return StrFlag;
         }




         private bool ChkInnerGridReturntopartyQty(DataTable DataTab)
         {
            
             Double Schqty = 0, SchDtQty = 0;
             bool StrFlag = true;
             try
             {
                 if (Convert.ToDouble(TxtReturnParty.Text) > 0)
                     {
                         Schqty = Convert.ToDouble(TxtReturnParty.Text);
                         StrFlag = true;
                         int inti = 0;
                         int intj = 0;
                         intj = DataTab.Rows.Count;
                         SchDtQty = 0;
                         int intr = 0;
                         intr = 0;
                         for (inti = 0; inti <= intj - 1; inti++)
                         {
                            
                                 SchDtQty = SchDtQty + Convert.ToDouble(DataTab.Rows[inti]["QTY"].ToString());
                                 intr += 1;
                         }
                         if (Schqty != SchDtQty)
                         {
                             if (TxtPartyType.Text == "Supplier")
                             {
                                 MessageBox.Show("ReturnTo Party Quantity and ReturnTo Party Reason Inner Quantity Mismatch ", SW.strCompanyName);
                             }
                             else
                             {
                                 MessageBox.Show("Scrap Quantity and Scrap Reason Inner Quantity Mismatch ", SW.strCompanyName);
                             }
                             StrFlag = false;
                             goto End;
                         }
                         SchDtQty = 0;
                     }
               
             }
             catch (Exception ex)
             {
                 MessageBox.Show(ex.Message.ToString());
             }
         End:
             return StrFlag;
         }

         private void TxtInspQty_Enter(object sender, EventArgs e)
         {
             TxtInspQty.SelectAll();
         }

         private void TxtAccQty_Enter(object sender, EventArgs e)
         {
             TxtAccQty.SelectAll();
         }

       

         private void TxtRejQty_Enter(object sender, EventArgs e)
         {
             TxtRejQty.SelectAll();
         }

         private void TxtReworkQty_Enter(object sender, EventArgs e)
         {
             TxtReworkQty.SelectAll();
         }

         private void TxtReturnParty_Enter(object sender, EventArgs e)
         {
             TxtReturnParty.SelectAll();
         }

         private void txtSupplier1_TextChanged(object sender, EventArgs e)
         {

         }

         private void TxtLocationCode_TextChanged(object sender, EventArgs e)
         {

         }

         private void TxtRejQty_TextChanged(object sender, EventArgs e)
         {

         }

         private void TxtFrom_TextChanged(object sender, EventArgs e)
         {

         }


    }
}