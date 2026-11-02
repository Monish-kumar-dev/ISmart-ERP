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
using C1.Win.C1FlexGrid;


namespace SWOT_MFG
{
    public partial class FrmJobCard : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        int _intIncNo;
        SqlConnection Con;
        String Flag = "1";
        double OrderQty = 0;
             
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

        public FrmJobCard()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void FrmJobCard_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWLabelColor(this);
                SW.SWGridColor(GrdType);
                SW.SWRowHeaderNo(GrdType);

                #region OldCode
                Color b = ColorTranslator.FromHtml("#233E6D");

                for (int i = 0; i <= 7; i++)
                {
                    DataGridViewColumn dataGridViewColumn = GrdSubAssemply.Columns[i];
                    dataGridViewColumn.HeaderCell.Style.BackColor = Color.LightBlue;
                    dataGridViewColumn.HeaderCell.Style.ForeColor = b;
                }

                for (int i = 8; i < 12; i++)
                {
                    DataGridViewColumn dataGridViewColumn2 = GrdSubAssemply.Columns[i];
                    dataGridViewColumn2.HeaderCell.Style.ForeColor = b;
                    dataGridViewColumn2.HeaderCell.Style.BackColor = Color.DeepSkyBlue;
                }
                #endregion

                cboLocationType.Text = "Inhouse";
                CmbProdType.Text = "FG";
                CmbSPrdType.Text = "FG";
                CmbProdType.Enabled = true;
                ChkSemiFinished.Enabled = false;
                cboLocationType.Enabled = true;
                chkJobCardClose.Visible = false;

                CmbJobCardType.Text = "Regular Jobcard";
                CmbJobType.Text = "Manufacturing";
                CmbJobType.Enabled = true;

              
                LblJType.Visible = true;
                CmbJobCardType.Visible = true;

                //if (MdlAuto.StrUserName == "SWOT")
                //{
                //    CmbJobCardType.Text = "Regular Jobcard";
                //    LblJType.Visible = true;
                //    CmbJobCardType.Visible = true;
                //}
                //else
                //{
                //    CmbJobCardType.Text = "Regular Jobcard";
                //    LblJType.Visible = false;
                //    CmbJobCardType.Visible = false;
                //}


                GridHeading();

                //SW.SWRowHeaderNo(GrdSubAssemply);
                SW.SetFunctionalrights("Production", "Job Card");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtLocationCode.Focus();
               // FillGrid();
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
                string LocCode, LocName, Prodtype;
                LocCode = TxtLocationCode.Text;
                LocName = TxtLocationName.Text;
                //if (cboLocationType.Text != "Subcontractor" && CmbProdType.Text == "FG")
                if (CmbProdType.Text == "FG" || CmbProdType.Text == "Sub Assembly" || CmbProdType.Text == "NPD")
                {
                    string spJobOrdNo = TxtJobOrderNo.Text;
                    string[] sps;
                    sps = spJobOrdNo.Split("/".ToCharArray());
                    string SplitJobOrdNo = sps[0].ToString();
                    if (BtnSubmit.Text == "&Submit")
                    {
                        if (TxtLocationCode.Text != "" && TxtJobOrderNo.Text != "")
                        {
                            _intIncNo = SW.SWGetMaxCodeFour("Tbl_JobCard", "IncNo", "LocationCode", TxtLocationCode.Text, "AccYear", SWOT_MFG.MdlAuto.StrAccYear, "JobOrderNo", TxtLocationCode.Text + TxtJobOrderNo.Text, "ProductType", CmbProdType.Text);
                            TxtJobno.Text = SplitJobOrdNo + "/" + Convert.ToString(string.Format("{0:D3}", _intIncNo));
                            TxtJobdate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                            TxtAccyear.Text = Convert.ToString(SW.STGenAccYear().ToString());

                            if (SW.SWValidateDate(Convert.ToDateTime(TxtJobdate.Text).ToString("MM/dd/yyyy")) == false)
                            {
                                TxtJobdate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                            }
                        }
                        else if (TxtLocationCode.Text != "" && CmbJobCardType.Text == "Open Jobcard")
                        {
                            _intIncNo = SW.SWGetMaxCodeThree("Tbl_JobCard", "IncNo", "LocationCode", TxtLocationCode.Text, "AccYear", SWOT_MFG.MdlAuto.StrAccYear, "JobcardOpenType", "Open Jobcard");
                            TxtJobno.Text = "OPJC" + "" + Convert.ToString(string.Format("{0:D5}", _intIncNo));
                            TxtJobdate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                            TxtAccyear.Text = Convert.ToString(SW.STGenAccYear().ToString());

                            if (SW.SWValidateDate(Convert.ToDateTime(TxtJobdate.Text).ToString("MM/dd/yyyy")) == false)
                            {
                                TxtJobdate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                            }
                        }
                        else if ((CmbProdType.Text == "Sub Assembly" || CmbProdType.Text == "NPD") && (CmbJobCardType.Text != "Open Jobcard"))
                        {
                          
                            CmbJobType.Visible = true;
                            Prodtype = "NPD";
                            if (CmbProdType.Text == "Sub Assembly")
                                Prodtype = "Sub";

                            if (cboLocationType.Text != "" && (CmbProdType.Text == "Sub Assembly" || CmbProdType.Text == "NPD"))
                            {
                                _intIncNo = SW.SWGetMaxCodeThree("Tbl_JobCard", "IncNo", "LocationCode", TxtLocationCode.Text, "AccYear", SWOT_MFG.MdlAuto.StrAccYear, "ProductType", CmbProdType.Text);
                                TxtJobno.Text = Prodtype.ToString() + Convert.ToString(string.Format("{0:D5}", _intIncNo));
                                TxtJobdate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                                TxtAccyear.Text = Convert.ToString(SW.STGenAccYear().ToString());

                                if (SW.SWValidateDate(Convert.ToDateTime(TxtJobdate.Text).ToString("MM/dd/yyyy")) == false)
                                {
                                    TxtJobdate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                                }

                            }

                        }

                    }
                    CmbProdType.Enabled = true;
                    ChkSemiFinished.Enabled = false;
                }
                else
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        if (TxtLocationCode.Text != "" && cboLocationType.Text != "" && CmbProdType.Text == "Loose")
                        {
                            _intIncNo = SW.SWGetMaxCodeThree("Tbl_JobCard", "IncNo", "LocationCode", TxtLocationCode.Text, "AccYear", SWOT_MFG.MdlAuto.StrAccYear, "ProductType",CmbProdType.Text);
                            TxtJobno.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                            TxtJobdate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                            TxtAccyear.Text = Convert.ToString(SW.STGenAccYear().ToString());

                            if (SW.SWValidateDate(Convert.ToDateTime(TxtJobdate.Text).ToString("MM/dd/yyyy")) == false)
                            {
                                TxtJobdate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                            }

                        }
                    }
                    CmbProdType.Enabled = true;
                    ChkSemiFinished.Enabled = false;
                }
                if (CmbProdType.Text == "NPD")
                {
                    string spJobOrdNo = TxtJobOrderNo.Text;
                    string[] sps;
                    sps = spJobOrdNo.Split("/".ToCharArray());
                    string SplitJobOrdNo = sps[0].ToString();
                    if (BtnSubmit.Text == "&Submit")
                    {
                        if (TxtLocationCode.Text != "" && TxtJobOrderNo.Text != "")
                        {
                            _intIncNo = SW.SWGetMaxCodeThree("Tbl_JobCard", "IncNo", "LocationCode", TxtLocationCode.Text, "AccYear", SWOT_MFG.MdlAuto.StrAccYear,"ProductType", CmbProdType.Text);
                            TxtJobno.Text = SplitJobOrdNo + "/" + Convert.ToString(string.Format("{0:D3}", _intIncNo));
                            TxtJobdate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                            TxtAccyear.Text = Convert.ToString(SW.STGenAccYear().ToString());

                            if (SW.SWValidateDate(Convert.ToDateTime(TxtJobdate.Text).ToString("MM/dd/yyyy")) == false)
                            {
                                TxtJobdate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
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

        private void Digit()
        {
            if (TxtJobOrderQty.Text == "")
            {
                OrderQty = 0.0;
            }
            else
            {
                OrderQty = Convert.ToDouble(TxtJobOrderQty.Text);
            }
            if (TxtJobQty.Text == "") TxtJobQty.Text = "0";
            if (TxtTotQty.Text == "") TxtTotQty.Text = "0";
            if (TxtBalJOQty.Text == "") TxtBalJOQty.Text = "0";
        }

        private void DeleteTable(String Type)
        {
            try
            {
                DataTable DtDelete = new DataTable();
                DtDelete = BL.JobCardSelect(Type, TxtLocationCode.Text + TxtJobno.Text + "/" + TxtAccyear.Text,"","","",CmbSPrdType.Text);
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
                if (StrAction == "Save")
                {
                    CodeGen();
                }

                DataTable DtInsert = new DataTable();
                DataTable DtData = new DataTable();
                DataTable DtAllocate = new DataTable();
                DataTable DtAllocatePO = new DataTable();
                DataTable DtPO = new DataTable();
                DataRow DRowPO = null;

                string com = TxtLocationCode.Text + TxtJobno.Text + "/" + TxtAccyear.Text;

                DataRow DRow = null;
                DtData.Columns.Add(new DataColumn("JobCardNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("SubAssJobCardNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData.Columns.Add(new DataColumn("BOMQty", typeof(string)));
                DtData.Columns.Add(new DataColumn("UOM", typeof(string)));
                DtData.Columns.Add(new DataColumn("StockQty", typeof(string)));
                DtData.Columns.Add(new DataColumn("ReservedQty", typeof(string)));
                DtData.Columns.Add(new DataColumn("JobCardQty", typeof(string)));
                DtData.Columns.Add(new DataColumn("SINO", typeof(int)));
                DtData.Columns.Add(new DataColumn("SAQty", typeof(string)));
                DtData.Columns.Add(new DataColumn("EqualItemCode", typeof(string)));
                DtData.Columns.Add(new DataColumn("EqualStkQty", typeof(string)));
                DtData.Columns.Add(new DataColumn("EqualIssQty", typeof(string)));
                DtData.Columns.Add(new DataColumn("Norms", typeof(string)));
                DtData.Columns.Add(new DataColumn("ItemLevel", typeof(string)));
                DtData.Columns.Add(new DataColumn("ParentCode", typeof(string)));
                DtData.Columns.Add(new DataColumn("ParentJobcard", typeof(string)));
                DtData.Columns.Add(new DataColumn("MaterialType", typeof(string)));


                DtPO.Columns.Add(new DataColumn("JobCardNo", typeof(string)));
                DtPO.Columns.Add(new DataColumn("PoNo", typeof(string)));
                DtPO.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtPO.Columns.Add(new DataColumn("OpCode", typeof(string)));
                DtPO.Columns.Add(new DataColumn("PendingQty", typeof(string)));
                DtPO.Columns.Add(new DataColumn("BomQty", typeof(string)));
                DtPO.Columns.Add(new DataColumn("JobCardQty", typeof(string)));
                DtPO.Columns.Add(new DataColumn("SlNo", typeof(string)));
                

                for (int i = 1; i < GridJobCardSA.Rows.Count - 1; i++)
                {
                     DRow = DtData.NewRow();
                     #region Old Code
                     //DRow["JobCardNo"] = Convert.ToString(com);
                     //DRow["SubAssJobCardNo"] = TxtLocationCode.Text + Convert.ToString(GrdSubAssemply.Rows[i].Cells[0].Value);
                     //DRow["ItemCode"] = Convert.ToString(GrdSubAssemply.Rows[i].Cells[1].Value);
                     //DRow["BOMQty"] = Convert.ToString(GrdSubAssemply.Rows[i].Cells[4].Value);
                     //DRow["UOM"] = Convert.ToString(GrdSubAssemply.Rows[i].Cells[3].Value);
                     //DRow["StockQty"] = Convert.ToString(GrdSubAssemply.Rows[i].Cells[5].Value);
                     //DRow["SAQty"] = Convert.ToString(GrdSubAssemply.Rows[i].Cells[6].Value);
                     //DRow["JobCardQty"] = Convert.ToString(GrdSubAssemply.Rows[i].Cells[7].Value);
                     //DRow["EqualItemCode"] = Convert.ToString(GrdSubAssemply.Rows[i].Cells[8].Value);
                     //DRow["EqualStkQty"] = Convert.ToString(GrdSubAssemply.Rows[i].Cells[10].Value);
                     //DRow["EqualIssQty"] = Convert.ToString(GrdSubAssemply.Rows[i].Cells[11].Value);
                     #endregion

                    DRow["JobCardNo"] = Convert.ToString(com);
                    DRow["SubAssJobCardNo"] = TxtLocationCode.Text + Convert.ToString(GridJobCardSA[i, 1]);
                    DRow["ItemCode"] = Convert.ToString(GridJobCardSA[i, 2]).TrimStart();
                    DRow["BOMQty"] = Convert.ToString(GridJobCardSA[i, 6]);
                    DRow["UOM"] = Convert.ToString(GridJobCardSA[i, 5]);
                    DRow["StockQty"] = Convert.ToString(GridJobCardSA[i, 7]);
                    DRow["ReservedQty"] = Convert.ToString(GridJobCardSA[i, 8]);
                    DRow["SAQty"] = Convert.ToString(GridJobCardSA[i, 9]);
                    DRow["JobCardQty"] = Convert.ToString(GridJobCardSA[i, 10]);
                    DRow["EqualItemCode"] = Convert.ToString(GridJobCardSA[i, 11]);
                    DRow["EqualStkQty"] = Convert.ToString(GridJobCardSA[i, 13]);
                    DRow["EqualIssQty"] = Convert.ToString(GridJobCardSA[i, 14]);
                    DRow["Norms"] = Convert.ToString(GridJobCardSA[i, 15]);
                    DRow["ItemLevel"] = Convert.ToString(GridJobCardSA[i, 16]);
                    DRow["ParentCode"] = Convert.ToString(GridJobCardSA[i, 17]);
                    DRow["ParentJobcard"] = Convert.ToString(GridJobCardSA[i, 18]);
                    DRow["MaterialType"] = Convert.ToString(GridJobCardSA[i, 19]); 
                    DRow["SINO"] = Convert.ToInt32(i + 1);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }


                for (int i = 1; i < GrdScPoDetails.Rows.Count - 1; i++)
                {

                    if (string.IsNullOrEmpty(Convert.ToString(GrdScPoDetails[i, 8])))  GrdScPoDetails[i, 6] = "0.0";

                    if (Convert.ToDouble((GrdScPoDetails[i, 8]))>0)
                    {
                        DRowPO = DtPO.NewRow();
                        DRowPO["JobCardNo"] = Convert.ToString(com);
                        DRowPO["PoNo"] = Convert.ToString(GrdScPoDetails[i, 1]);
                        DRowPO["ItemCode"] = Convert.ToString(GrdScPoDetails[i, 3]);
                        DRowPO["OpCode"] = Convert.ToString(GrdScPoDetails[i, 5]);
                        DRowPO["PendingQty"] = Convert.ToString(GrdScPoDetails[i, 6]);
                        DRowPO["BomQty"] = Convert.ToString(GrdScPoDetails[i, 7]);
                        DRowPO["JobCardQty"] = Convert.ToString(GrdScPoDetails[i,8]);
                        DRowPO["SlNo"] =Convert.ToInt16(i + 1);
                        DtPO.Rows.Add(DRowPO);
                        DtAllocatePO = DtPO;
                    }
                }


                if (StrAction == "Save")
                {
                    CodeGen();
                }

                string SFToComponent = "";
                if (ChkSemiFinished.Checked == true)
                {   
                    SFToComponent = "1";
                }
                else
                {
                    SFToComponent = "0";
                }


                string JobCardClose = "";
                if (chkJobCardClose.Checked == true)
                {
                    JobCardClose = "1";
                }
                else
                {
                    JobCardClose = "0";
                }
                string Codegen = "", JobOrderNo="";
                if ((CmbProdType.Text == "FG" && CmbJobCardType.Text != "Open Jobcard" || CmbProdType.Text == "NPD" || CmbProdType.Text == "Sub Assembly") && CmbJobCardType.Text != "Open Jobcard" && TxtJobOrderNo.Text !="")
                {
                    string sp = TxtJobno.Text;
                    string[] sps;
                    sps = sp.Split("/".ToCharArray());
                    Codegen = sps[1].ToString();
                    JobOrderNo = TxtLocationCode.Text + TxtJobOrderNo.Text;
                }
                else
                {
                    Codegen = _intIncNo.ToString();
                }

                //if (CmbProdType.Text == "Loose")
                //{
                //    CmbJobType.Text = "Manufacturing";
                //}
                DtInsert = BL.GetJobCard(com.ToString(), TxtJobdate.Text, Codegen.ToString(), TxtAccyear.Text, JobOrderNo.ToString(), TxtJobOrderDate.Text,
                TxtItemCode.Text, TxtGroupcode.Text, TxtBuffQty.Text,TxtJobOrderQty.Text, TxtUom.Text, TxtJobQty.Text, TxtTotQty.Text,
                SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), Type, TxtLocationCode.Text,TxtBalJOQty.Text, 
                DtAllocate,CmbProdType.Text,SFToComponent,txtLooseFgCode.Text,cboLocationType.Text,JobCardClose,Convert.ToInt16(1),txtOpCode.Text,
                txtItemType.Text, DtAllocatePO, txtScCode.Text, CmbJobType.Text, TxtCust.Text, CmbJobCardType.Text, txtRemarks.Text, TxtStockQty.Text);
              
                ErrorResult = BL.checkErrorinDatatable(DtInsert);
                if (ErrorResult == "No Error" || ErrorResult == "No Records")
                {
                    MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                    if (MessageBox.Show("Do You Want Print The Details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        FrmRptView frmrep = new FrmRptView("Reports\\JobcardRpt.rpt", ("({Tbl_JobCard.JobCardNo} = '") + com + "')", "Bt", "", "", 0, "");
                        frmrep.Show();
                        frmrep.BringToFront();
                    }
                    SW.SWCntrlsClear(this);
                    GrdSubAssemply.Rows.Clear();

                    GridJobCardSA.Clear(C1.Win.C1FlexGrid.ClearFlags.Content, 1, 1, GridJobCardSA.Rows.Count, GridJobCardSA.Cols.Count);
                    GridHeading();
                    CmbProdType.Text = "FG";
                    cboLocationType.Text = "Inhouse";
                    CmbJobType.Text = "Manufacturing";
                    CmbJobCardType.Text = "Regular Jobcard";
                    SW.SetFunctionalrights("Production", "Job Card");
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    TxtLocationCode.Focus();
                    ChkSemiFinished.Checked = false;
                    chkJobCardClose.Checked = false;
                    chkJobCardClose.Visible = false;
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                    CmbJobType.Visible = true;
                    GrdScPoDetails.Rows.Count = 1;
                   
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
                        if (string.IsNullOrEmpty(TxtSJobcard.Text) && !string.IsNullOrEmpty(TxtSItem.Text))
                        {
                            SW.SWComSearch("SELECT DISTINCT JobCardNo,JobCardDate,A.ItemCode,B.ItemName FROM Tbl_JobCard A,Tbl_ItemHd B where A.ItemCode = B.ItemCode and A.AccYear='" + MdlAuto.StrAccYear + "'  and JobCardDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) and A.ItemCode = '" + TxtSItem.Text + "' and A.ProductType = '" + CmbSPrdType.Text + "'", "JobCard", "JobCardNo", "JobCardDate", this, "where", "JobCard No", "JobCard Date", "desc", "A.ItemCode", "Item Code", "B.ItemName", "Item Name", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (string.IsNullOrEmpty(TxtSJobcard.Text) && !string.IsNullOrEmpty(TxtSItem.Text))
                        {
                            SW.SWComSearch("SELECT DISTINCT JobCardNo,JobCardDate,A.ItemCode,B.ItemName FROM Tbl_JobCard A,Tbl_ItemHd B where A.ItemCode = B.ItemCode and A.AccYear='" + MdlAuto.StrAccYear + "' and  JobCardDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) and JobCardNo = '" + TxtSJobcard.Text + "' and A.ProductType = '" + CmbSPrdType.Text + "'", "JobCard", "JobCardNo", "JobCardDate", this, "where", "JobCard No", "JobCard Date", "desc", "A.ItemCode", "Item Code", "B.ItemName", "Item Name", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("SELECT DISTINCT JobCardNo,JobCardDate,A.ItemCode,B.ItemName FROM Tbl_JobCard A,Tbl_ItemHd B where A.ItemCode = B.ItemCode and A.AccYear='" + MdlAuto.StrAccYear + "' and  JobCardDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) and A.ProductType = '" + CmbSPrdType.Text + "'", "JobCard", "JobCardNo", "JobCardDate", this, "where", "JobCard No", "JobCard Date", "desc", "A.ItemCode", "Item Code", "B.ItemName", "Item Name", "", "", "", "", "", "", "", 0, "");
                        }
                        break;
                        
                    case "Location":
                       /// String StrSql = "SELECT distinct A.LocationCode , B.LocationName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '"+MdlAuto.StrUserName+"'";
                        String StrSql = "SELECT distinct A.LocationCode , a.LocationName FROM  Tbl_Location a where a.LocationCode<>'' ";
                        SW.SWComSearch(StrSql, "Location", "A.LocationCode", "a.LocationName", this, "where", "Location Code", "Location Name", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "JobOrder":
                        //String SQl = "SELECT DISTINCT B.GrdJobOrderNo,B.ItemCode,C.ItemName from Tbl_JobOrderHd A,Tbl_JobOrderDt B,Tbl_ItemHd C where A.JobOrderNo = B.JobOrderNo and B.ItemCode = C.ItemCode and A.LocationCode = '" + TxtLocationCode.Text + "'";
                        if (CmbProdType.Text == "Sub Assembly" && CmbJobType.Text == "Manufacturing")
                        {
                            // SW.SWComSearch("SELECT DISTINCT a.SubAssJobCardNo,a.JobOrderDt,a.ItemCode,a.ItemName  from ViwJobCardPnd a,ViwItemApprovals b where  a.ItemCode=b.ItemCode and  b.MainGroup='FG'  and a.LocationCode = '" + TxtLocationCode.Text + "'", "JobOrder", "a.SubAssJobCardNo", "a.JobOrderDt", this, "where", "Production Schedule No", "Production Schedule Date", "Desc", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "", "", "", "", "", "", "", 0, "");
                            //SW.SWComSearch("SELECT DISTINCT a.SubAssJobCardNo,a.JobOrderDt,a.ItemCode,a.ItemName  from ViwJobCardPnd a where  left(a.ItemCode,2)='FG' and a.LocationCode = '" + TxtLocationCode.Text + "'  and a.Accyear='" + MdlAuto.StrAccYear + "' and  a.JcNo=" + MdlAuto.CurrentJCNo + " ", "JobOrder", "a.SubAssJobCardNo", "a.JobOrderDt", this, "where", "Production Schedule No", "Production Schedule Date", "Desc", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "", "", "", "", "", "", "", 0, "");
                            //SW.SWComSearch("select a.SubAssJobCardNo,a.JobOrderDt,a.ItemCode,a.ItemName,a.CustomerPartNo from(SELECT DISTINCT a.SubAssJobCardNo,a.JobOrderDt,a.ItemCode,a.ItemName,b.CustomerPartNo  from ViwJobCardPnd a,Tbl_ItemHd b,Tbl_JobOrderDt c,Tbl_JobOrderHd d where a.ItemCode=b.ItemCode and a.LocationCode = '" + TxtLocationCode.Text + "'  and a.Accyear='" + MdlAuto.StrAccYear + "' and a.SubAssJobCardNo=c.GrdJobOrderNo and c.JobOrderNo = D.JobOrderNo and d.SchMonth=convert(varchar(3),datename(MONTH,GETDATE())) and (d.CarryForward is null or d.CarryForward=0) and (d.pClose is null or d.pClose=0) union SELECT DISTINCT a.SubAssJobCardNo,a.JobOrderDt,a.ItemCode,a.ItemName,b.CustomerPartNo  from ViwJobCardPnd a,Tbl_ItemHd b,Tbl_JobOrderDt c,Tbl_JobOrderHd d where a.ItemCode=b.ItemCode and a.LocationCode = '" + TxtLocationCode.Text + "'  and a.Accyear='" + MdlAuto.StrAccYear + "' and a.SubAssJobCardNo=c.GrdJobOrderNo and c.JobOrderNo = D.JobOrderNo and (d.CarryForward=1) and (d.pClose is null or d.pClose=0))a ", "JobOrder", "a.SubAssJobCardNo", "a.JobOrderDt", this, "", "Production Schedule No", "Production Schedule Date", "Desc", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "a.CustomerPartNo", "Customer Part No", "", "", "", "", "", 0, "");
                            // and d.SchMonth=convert(varchar(3),datename(MONTH,GETDATE()))
                            SW.SWComSearch("select a.SubAssJobCardNo,a.JobOrderDt,a.ItemCode,a.ItemName,a.CustomerPartNo from(SELECT DISTINCT a.SubAssJobCardNo,a.JobOrderDt,a.ItemCode,a.ItemName,b.CustomerPartNo  from ViwJobCardPnd a,Tbl_ItemHd b,Tbl_JobOrderDt c,Tbl_JobOrderHd d where a.ItemCode=b.ItemCode and b.Category='Sub Assembly' and a.LocationCode = '" + TxtLocationCode.Text + "'  and a.Accyear='" + MdlAuto.StrAccYear + "' and a.SubAssJobCardNo=c.GrdJobOrderNo and c.JobOrderNo = D.JobOrderNo    and (d.pClose is null or d.pClose=0) and b.NPD='0' and b.Category='" + CmbProdType.Text + "' union SELECT DISTINCT a.SubAssJobCardNo,a.JobOrderDt,a.ItemCode,a.ItemName,b.CustomerPartNo  from ViwJobCardPnd a,Tbl_ItemHd b,Tbl_JobOrderDt c,Tbl_JobOrderHd d where a.ItemCode=b.ItemCode and a.LocationCode = '" + TxtLocationCode.Text + "'  and a.Accyear='" + MdlAuto.StrAccYear + "' and a.SubAssJobCardNo=c.GrdJobOrderNo and c.JobOrderNo = D.JobOrderNo and (d.CarryForward=1) and (d.pClose is null or d.pClose=0) and b.NPD='0' and b.Category='" + CmbProdType.Text + "')a ", "JobOrder", "a.SubAssJobCardNo", "a.JobOrderDt", this, "", "Production Schedule No", "Production Schedule Date", "Desc", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "a.CustomerPartNo", "Customer Part No", "", "", "", "", "", 0, "");
                        }

                        else if (CmbProdType.Text == "FG"  && CmbJobType.Text=="Manufacturing")
                        {
                           // SW.SWComSearch("SELECT DISTINCT a.SubAssJobCardNo,a.JobOrderDt,a.ItemCode,a.ItemName  from ViwJobCardPnd a,ViwItemApprovals b where  a.ItemCode=b.ItemCode and  b.MainGroup='FG'  and a.LocationCode = '" + TxtLocationCode.Text + "'", "JobOrder", "a.SubAssJobCardNo", "a.JobOrderDt", this, "where", "Production Schedule No", "Production Schedule Date", "Desc", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "", "", "", "", "", "", "", 0, "");
                            //SW.SWComSearch("SELECT DISTINCT a.SubAssJobCardNo,a.JobOrderDt,a.ItemCode,a.ItemName  from ViwJobCardPnd a where  left(a.ItemCode,2)='FG' and a.LocationCode = '" + TxtLocationCode.Text + "'  and a.Accyear='" + MdlAuto.StrAccYear + "' and  a.JcNo=" + MdlAuto.CurrentJCNo + " ", "JobOrder", "a.SubAssJobCardNo", "a.JobOrderDt", this, "where", "Production Schedule No", "Production Schedule Date", "Desc", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "", "", "", "", "", "", "", 0, "");
                            //SW.SWComSearch("select a.SubAssJobCardNo,a.JobOrderDt,a.ItemCode,a.ItemName,a.CustomerPartNo from(SELECT DISTINCT a.SubAssJobCardNo,a.JobOrderDt,a.ItemCode,a.ItemName,b.CustomerPartNo  from ViwJobCardPnd a,Tbl_ItemHd b,Tbl_JobOrderDt c,Tbl_JobOrderHd d where a.ItemCode=b.ItemCode and a.LocationCode = '" + TxtLocationCode.Text + "'  and a.Accyear='" + MdlAuto.StrAccYear + "' and a.SubAssJobCardNo=c.GrdJobOrderNo and c.JobOrderNo = D.JobOrderNo and d.SchMonth=convert(varchar(3),datename(MONTH,GETDATE())) and (d.CarryForward is null or d.CarryForward=0) and (d.pClose is null or d.pClose=0) union SELECT DISTINCT a.SubAssJobCardNo,a.JobOrderDt,a.ItemCode,a.ItemName,b.CustomerPartNo  from ViwJobCardPnd a,Tbl_ItemHd b,Tbl_JobOrderDt c,Tbl_JobOrderHd d where a.ItemCode=b.ItemCode and a.LocationCode = '" + TxtLocationCode.Text + "'  and a.Accyear='" + MdlAuto.StrAccYear + "' and a.SubAssJobCardNo=c.GrdJobOrderNo and c.JobOrderNo = D.JobOrderNo and (d.CarryForward=1) and (d.pClose is null or d.pClose=0))a ", "JobOrder", "a.SubAssJobCardNo", "a.JobOrderDt", this, "", "Production Schedule No", "Production Schedule Date", "Desc", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "a.CustomerPartNo", "Customer Part No", "", "", "", "", "", 0, "");
                            // and d.SchMonth=convert(varchar(3),datename(MONTH,GETDATE()))
                            //SW.SWComSearch("select a.SubAssJobCardNo,a.JobOrderDt,a.ItemCode,a.ItemName,a.CustomerPartNo from(SELECT DISTINCT a.SubAssJobCardNo,a.JobOrderDt,a.ItemCode,a.ItemName,b.CustomerPartNo  from ViwJobCardPnd a,Tbl_ItemHd b,Tbl_JobOrderDt c,Tbl_JobOrderHd d where a.ItemCode=b.ItemCode and a.LocationCode = '" + TxtLocationCode.Text + "'  and a.Accyear='" + MdlAuto.StrAccYear + "' and a.SubAssJobCardNo=c.GrdJobOrderNo and c.JobOrderNo = D.JobOrderNo and b.NPD='0' and b.mainGroup = 'FG' and (d.pClose is null or d.pClose=0) union SELECT DISTINCT a.SubAssJobCardNo,a.JobOrderDt,a.ItemCode,a.ItemName,b.CustomerPartNo  from ViwJobCardPnd a,Tbl_ItemHd b,Tbl_JobOrderDt c,Tbl_JobOrderHd d where a.ItemCode=b.ItemCode and a.LocationCode = '" + TxtLocationCode.Text + "'  and a.Accyear='" + MdlAuto.StrAccYear + "' and a.SubAssJobCardNo=c.GrdJobOrderNo and c.JobOrderNo = D.JobOrderNo and (d.CarryForward=1) and (d.pClose is null or d.pClose=0) and b.NPD='0' and b.mainGroup = 'FG')a ", "JobOrder", "a.SubAssJobCardNo", "a.JobOrderDt", this, "", "Production Schedule No", "Production Schedule Date", "Desc", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "a.CustomerPartNo", "Customer Part No", "", "", "", "", "", 0, "");
                            SW.SWComSearch("select a.SubAssJobCardNo,a.JobOrderDt,a.ItemCode,a.ItemName,a.CustomerPartNo from(SELECT DISTINCT a.SubAssJobCardNo,a.JobOrderDt,a.ItemCode,a.ItemName,b.CustomerPartNo  from ViwJobCardPnd a,Tbl_ItemHd b,Tbl_JobOrderDt c,Tbl_JobOrderHd d where a.ItemCode=b.ItemCode and a.LocationCode = '" + TxtLocationCode.Text + "'  and a.Accyear='" + MdlAuto.StrAccYear + "' and a.SubAssJobCardNo=c.GrdJobOrderNo and c.JobOrderNo = D.JobOrderNo and b.NPD='0'  and (d.pClose is null or d.pClose=0) union SELECT DISTINCT a.SubAssJobCardNo,a.JobOrderDt,a.ItemCode,a.ItemName,b.CustomerPartNo  from ViwJobCardPnd a,Tbl_ItemHd b,Tbl_JobOrderDt c,Tbl_JobOrderHd d where a.ItemCode=b.ItemCode and a.LocationCode = '" + TxtLocationCode.Text + "'  and a.Accyear='" + MdlAuto.StrAccYear + "' and a.SubAssJobCardNo=c.GrdJobOrderNo and c.JobOrderNo = D.JobOrderNo and (d.CarryForward=1) and (d.pClose is null or d.pClose=0) and b.NPD='0' )a ", "JobOrder", "a.SubAssJobCardNo", "a.JobOrderDt", this, "", "Production Schedule No", "Production Schedule Date", "Desc", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "a.CustomerPartNo", "Customer Part No", "", "", "", "", "", 0, "");

                        }

                        else if (  CmbProdType.Text == "Sub Assembly" && CmbJobType.Text == "Labour")
                        {
                            // and d.SchMonth=convert(varchar(3),datename(MONTH,GETDATE()))
                            SW.SWComSearch("select a.SubAssJobCardNo,a.JobOrderDt,a.ItemCode,a.ItemName,a.CustomerPartNo,a.CustomerName from(SELECT DISTINCT a.SubAssJobCardNo,a.JobOrderDt,a.ItemCode,a.ItemName,b.CustomerPartNo,e.CustomerName from ViwJobCardPnd a,Tbl_ItemHd b,Tbl_JobOrderDt c,Tbl_JobOrderHd d,Tbl_CustomerHt e where a.ItemCode=b.ItemCode and a.LocationCode = '" + TxtLocationCode.Text + "'  and a.Accyear='" + MdlAuto.StrAccYear + "' and c.CustomerCode=e.CustomerCode and a.SubAssJobCardNo=c.GrdJobOrderNo and c.JobOrderNo = D.JobOrderNo and (d.CarryForward is null or d.CarryForward=0) and (d.pClose is null or d.pClose=0) and b.NPD='0'  union SELECT DISTINCT a.SubAssJobCardNo,a.JobOrderDt,a.ItemCode,a.ItemName,b.CustomerPartNo,e.CustomerName  from ViwJobCardPnd a,Tbl_ItemHd b,Tbl_JobOrderDt c,Tbl_JobOrderHd d,Tbl_CustomerHt e where a.ItemCode=b.ItemCode and a.LocationCode = '" + TxtLocationCode.Text + "'  and a.Accyear='" + MdlAuto.StrAccYear + "' and  c.CustomerCode=e.CustomerCode and a.SubAssJobCardNo=c.GrdJobOrderNo and c.JobOrderNo = D.JobOrderNo and (d.CarryForward=1) and (d.pClose is null or d.pClose=0) and b.NPD='0' )a ", "JobOrder", "a.SubAssJobCardNo", "a.JobOrderDt", this, "", "Production Schedule No", "Production Schedule Date", "Desc", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "a.CustomerPartNo", "Customer Part No", "a.CustomerName", "Customer Name", "", "", "", 0, "");
                        }

                        else  if (CmbProdType.Text == "FG" && CmbJobType.Text == "Labour")
                        {
                            // and d.SchMonth=convert(varchar(3),datename(MONTH,GETDATE()))
                            SW.SWComSearch("select a.SubAssJobCardNo,a.JobOrderDt,a.ItemCode,a.ItemName,a.CustomerPartNo,a.CustomerName from(SELECT DISTINCT a.SubAssJobCardNo,a.JobOrderDt,a.ItemCode,a.ItemName,b.CustomerPartNo,e.CustomerName from ViwJobCardPnd a,Tbl_ItemHd b,Tbl_JobOrderDt c,Tbl_JobOrderHd d,Tbl_CustomerHt e where a.ItemCode=b.ItemCode and a.LocationCode = '" + TxtLocationCode.Text + "'  and a.Accyear='" + MdlAuto.StrAccYear + "' and c.CustomerCode=e.CustomerCode and a.SubAssJobCardNo=c.GrdJobOrderNo and c.JobOrderNo = D.JobOrderNo and (d.CarryForward is null or d.CarryForward=0) and (d.pClose is null or d.pClose=0) and b.NPD='0'  union SELECT DISTINCT a.SubAssJobCardNo,a.JobOrderDt,a.ItemCode,a.ItemName,b.CustomerPartNo,e.CustomerName  from ViwJobCardPnd a,Tbl_ItemHd b,Tbl_JobOrderDt c,Tbl_JobOrderHd d,Tbl_CustomerHt e where a.ItemCode=b.ItemCode and a.LocationCode = '" + TxtLocationCode.Text + "'  and a.Accyear='" + MdlAuto.StrAccYear + "' and  c.CustomerCode=e.CustomerCode and a.SubAssJobCardNo=c.GrdJobOrderNo and c.JobOrderNo = D.JobOrderNo and (d.CarryForward=1) and (d.pClose is null or d.pClose=0) and b.NPD='0' )a ", "JobOrder", "a.SubAssJobCardNo", "a.JobOrderDt", this, "", "Production Schedule No", "Production Schedule Date", "Desc", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "a.CustomerPartNo", "Customer Part No", "a.CustomerName", "Customer Name", "", "", "", 0, "");
                        }
                        if (CmbProdType.Text == "NPD" && CmbJobType.Text == "Manufacturing")
                        {
                            SW.SWComSearch("select a.SubAssJobCardNo,a.JobOrderDt,a.ItemCode,a.ItemName,a.CustomerPartNo from(SELECT DISTINCT a.SubAssJobCardNo,a.JobOrderDt,a.ItemCode,a.ItemName,b.CustomerPartNo  from ViwJobCardPnd a,Tbl_ItemHd b,Tbl_JobOrderDt c,Tbl_JobOrderHd d where a.ItemCode=b.ItemCode and a.LocationCode = '" + TxtLocationCode.Text + "'  and a.Accyear='" + MdlAuto.StrAccYear + "' and a.SubAssJobCardNo=c.GrdJobOrderNo and c.JobOrderNo = D.JobOrderNo and b.NPD='1'  union SELECT DISTINCT a.SubAssJobCardNo,a.JobOrderDt,a.ItemCode,a.ItemName,b.CustomerPartNo  from ViwJobCardPnd a,Tbl_ItemHd b,Tbl_JobOrderDt c,Tbl_JobOrderHd d where a.ItemCode=b.ItemCode and a.LocationCode = '" + TxtLocationCode.Text + "'  and a.Accyear='" + MdlAuto.StrAccYear + "' and a.SubAssJobCardNo=c.GrdJobOrderNo and c.JobOrderNo = D.JobOrderNo and (d.CarryForward=1) and (d.pClose is null or d.pClose=0) and b.NPD='1' )a ", "JobOrder", "a.SubAssJobCardNo", "a.JobOrderDt", this, "", "Production Schedule No", "Production Schedule Date", "Desc", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "a.CustomerPartNo", "Customer Part No", "", "", "", "", "", 0, "");
                        }
                        if (CmbProdType.Text == "NPD" && CmbJobType.Text == "Labour")
                        {
                            SW.SWComSearch("select a.SubAssJobCardNo,a.JobOrderDt,a.ItemCode,a.ItemName,a.CustomerPartNo,a.CustomerName from(SELECT DISTINCT a.SubAssJobCardNo,a.JobOrderDt,a.ItemCode,a.ItemName,b.CustomerPartNo,e.CustomerName from ViwJobCardPnd a,Tbl_ItemHd b,Tbl_JobOrderDt c,Tbl_JobOrderHd d,Tbl_CustomerHt e where a.ItemCode=b.ItemCode and a.LocationCode = '" + TxtLocationCode.Text + "'  and a.Accyear='" + MdlAuto.StrAccYear + "' and c.CustomerCode=e.CustomerCode and a.SubAssJobCardNo=c.GrdJobOrderNo and c.JobOrderNo = D.JobOrderNo and (d.CarryForward is null or d.CarryForward=0) and (d.pClose is null or d.pClose=0) and b.NPD='1' union SELECT DISTINCT a.SubAssJobCardNo,a.JobOrderDt,a.ItemCode,a.ItemName,b.CustomerPartNo,e.CustomerName  from ViwJobCardPnd a,Tbl_ItemHd b,Tbl_JobOrderDt c,Tbl_JobOrderHd d,Tbl_CustomerHt e where a.ItemCode=b.ItemCode and a.LocationCode = '" + TxtLocationCode.Text + "'  and a.Accyear='" + MdlAuto.StrAccYear + "' and  c.CustomerCode=e.CustomerCode and a.SubAssJobCardNo=c.GrdJobOrderNo and c.JobOrderNo = D.JobOrderNo and (d.CarryForward=1) and (d.pClose is null or d.pClose=0)and b.NPD='1' )a ", "JobOrder", "a.SubAssJobCardNo", "a.JobOrderDt", this, "", "Production Schedule No", "Production Schedule Date", "Desc", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "a.CustomerPartNo", "Customer Part No", "a.CustomerName", "Customer Name", "", "", "", 0, "");
                        }

                        else if (CmbProdType.Text == "Loose")
                        {
                            //SW.SWComSearch("SELECT DISTINCT a.SubAssJobCardNo,a.JobOrderDt,a.ItemCode,a.ItemName  from ViwJobCardPnd a,ViwItemApprovals b where  a.ItemCode=b.ItemCode and  b.MainGroup='FG'  and a.LocationCode = '" + TxtLocationCode.Text + "'", "JobOrderLoose", "a.SubAssJobCardNo", "a.JobOrderDt", this, "where", "Production Schedule No", "Production Schedule Date", "Desc", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "", "", "", "", "", "", "", 0, "");
                            SW.SWComSearch("SELECT DISTINCT a.SubAssJobCardNo,a.JobOrderDt,a.ItemCode,a.ItemName,c.CustomerPartNo  from ViwJobCardPnd a,(select a.MainGroupCode,a.SubGroupCode, a.ItemCode  from Tbl_ItemApproval a,Tbl_BOMApproval b,Tbl_FlowProApproval c where a.ItemCode=b.ItemCode and a.ItemCode=c.ItemCode and b.ItemCode=c.ItemCode) as b,Tbl_ItemHd c where a.ItemCode=c.ItemCode and a.ItemCode=b.ItemCode and  b.MainGroupCode='FG'  and a.LocationCode = '" + TxtLocationCode.Text + "' and  right(a.SubAssJobCardNo,9)='" + MdlAuto.StrAccYearNew + "' ", "JobOrderLoose", "a.SubAssJobCardNo", "a.JobOrderDt", this, "where", "Production Schedule No", "Production Schedule Date", "Desc", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "c.CustomerPartNo", "Customer Part No", "", "", "", "", "", 0, "");
                        }
                        break;

                     case "Customer":
                        SW.SWComSearch("select Distinct a.CustomerCode,b.CustomerName from Tbl_CustItemDt a ,Tbl_CustomerHt b where a.CustomerCode=b.CustomerCode and a.Itemcode='" + TxtItemCode.Text + "'  ", "Customer", "a.CustomerCode", "b.CustomerName", this, "where", "Customer Code", "Customer Name", "Desc", "", " ", "", "", "", "", "", "", "", "", "", 0, "");
                      
                    break;
                     
                    //case "Item": //123
                    //    //  SW.SWComSearch("select ItemCode,ItemName,Qty,UOM  from ViwJCLooseItemPnd  where LocationCode='" + TxtLocationCode.Text + "' and JobOrderNo='"+ TxtLocationCode.Text+""+TxtJobOrderNo.Text +"' and FGCode='"+ txtLooseFgCode.Text+"'  ", "Item", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "Qty", "Qty","Uom", "Uom", "", "", "", "", "", "", "", 0, "");
                    //    string subGroup = SW.SWGet_Name("SubGroup", "Tbl_ItemHd", "ItemCode", txtLooseFgCode.Text);

                    //    if (cboLocationType.Text == "Subcontractor")
                    //    {
                    //        ///SW.SWComSearch("select distinct  a.ItemCode,a.ItemName,a.UOM   fro
                    //        ///m  ViwItem a,Tbl_BOMApproval b where a.ItemCode=b.ItemCode and a.MainGroup='CM' and a.SubGroup='" + subGroup + "' and  a.ItemCode  in (select distinct Itemcode  from Tbl_FlowProApproval) ", "Item", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Desc", "a.uom", "Uom", "", "", "", "", "", "", "", "", "", 0, "");
                    //        string sql = "select  b.PartyName,a.ItemCode,a.CustomerPartNo,a.ItemName,b.OperationCode,b.PendingQty,a.Uom  from ViwItemAllDetails a,(select  a1.ScCode,b1.PartyName,a1.ItemCode,a1.OperationCode,sum(a1.PendingQty) as PendingQty  from ViwScPoPnd a1,Tbl_VendorHd b1 where  a1.ScCode=b1.PartyCode and a1.LocationCode='" + TxtLocationCode.Text + "' Group by a1.ScCode,a1.ItemCode,a1.OperationCode,b1.PartyName) as b where a.ItemCode=b.ItemCode and a.MainGroup<>'' and a.MainGroup not in ('FG') and   a.ItemCode  in (select distinct Itemcode  from Tbl_FlowProApproval) ";
                    //        SW.SWComSearch(sql, "ItemSub", "b.PartyName", "a.ItemCode", this, "where", "Subcontractor Name", "Item Code", "Desc", "a.CustomerPartNo", "Customer PartNo", "a.ItemName", "Item Name", "b.OperationCode", "Operation Code", "b.PendingQty", "Pending Qty", "a.Uom", "Uom", "", 0, "");
                    //    }
                    //    else if (CmbJobCardType.Text == "Open Jobcard" && TxtJobOrderNo.Text == "")
                    //    {
                    //        SW.SWComSearch("select  distinct a.ItemCode,a.CustomerPartNo,a.ItemName,a.UOM   from  ViwItem a,Tbl_BOMApproval b where a.ItemCode=b.ItemCode and  a.MainGroup<>''   and  a.ItemCode in (select distinct Itemcode  from Tbl_FlowProApproval)", "Item", "a.ItemCode", "a.CustomerPartNo", this, "where", "Item Code", "Customer Part No", "Desc", "a.ItemName", "Item Name", "a.uom", "UOM", "", "", "", "", "", "", "", 0, "");
                    //    }
                        
                    //    else
                    //    {
                    //        SW.SWComSearch("select  distinct a.ItemCode,a.CustomerPartNo,a.ItemName,a.UOM   from  ViwItem a,Tbl_BOMApproval b where a.ItemCode=b.ItemCode and  a.MainGroup<>'FG'   and  a.ItemCode in (select distinct Itemcode  from Tbl_FlowProApproval)", "Item", "a.ItemCode", "a.CustomerPartNo", this, "where", "Item Code", "Customer Part No", "Desc", "a.ItemName", "Item Name", "a.uom", "UOM", "", "", "", "", "", "", "", 0, "");
                    //    }
                    //    break;
                     case "Item": 
                             
                         string subGroup = SW.SWGet_Name("SubGroup", "Tbl_ItemHd", "ItemCode", txtLooseFgCode.Text);

                    if (CmbProdType.Text == "NPD")
                    {

                        SW.SWComSearch("select  distinct a.ItemCode,a.CustomerPartNo,a.ItemName,a.UOM   from  ViwItem a,Tbl_BOMApproval b where a.ItemCode=b.ItemCode and  a.NPD='1'", "Item", "a.ItemCode", "a.CustomerPartNo", this, "where", "Item Code", "Customer Part No", "Desc", "a.ItemName", "Item Name", "a.uom", "UOM", "", "", "", "", "", "", "", 0, "");
                    }
                    else if (CmbJobCardType.Text == "Production Request" && CmbProdType.Text == "Sub Assembly" && cboLocationType.Text == "Subcontractor")
                    {
                        SW.SWComSearch("select  distinct a.ItemCode,a.CustomerPartNo,a.ItemName,a.UOM   from  ViwItem a,Tbl_BOMApproval b where a.ItemCode=b.ItemCode and  a.MainGroup<>'FG'   and  a.ItemCode in (select distinct Itemcode  from Tbl_FlowProApproval)", "Item", "a.ItemCode", "a.CustomerPartNo", this, "where", "Item Code", "Customer Part No", "Desc", "a.ItemName", "Item Name", "a.uom", "UOM", "", "", "", "", "", "", "", 0, "");
                    }

                    else if (cboLocationType.Text == "Subcontractor")
                    {
                        string sql = "select  b.PartyName,a.ItemCode,a.CustomerPartNo,a.ItemName,b.OperationCode,b.PendingQty,a.Uom  from ViwItemAllDetails a,(select  a1.ScCode,b1.PartyName,a1.ItemCode,a1.OperationCode,sum(a1.PendingQty) as PendingQty  from ViwScPoPnd a1,Tbl_VendorHd b1 where  a1.ScCode=b1.PartyCode and a1.LocationCode='" + TxtLocationCode.Text + "' Group by a1.ScCode,a1.ItemCode,a1.OperationCode,b1.PartyName) as b where a.ItemCode=b.ItemCode and a.MainGroup<>'' and a.MainGroup not in ('FG') and   a.ItemCode  in (select distinct Itemcode  from Tbl_FlowProApproval) ";
                        SW.SWComSearch(sql, "ItemSub", "b.PartyName", "a.ItemCode", this, "where", "Subcontractor Name", "Item Code", "Desc", "a.CustomerPartNo", "Customer PartNo", "a.ItemName", "Item Name", "b.OperationCode", "Operation Code", "b.PendingQty", "Pending Qty", "a.Uom", "Uom", "", 0, "");
                    }
                    else if (CmbJobCardType.Text == "Open Jobcard" && TxtJobOrderNo.Text == "")
                    {
                        SW.SWComSearch("select  distinct a.ItemCode,a.CustomerPartNo,a.ItemName,a.UOM   from  ViwItem a,Tbl_BOMApproval b where a.ItemCode=b.ItemCode and  a.MainGroup<>''   and  a.ItemCode in (select distinct Itemcode  from Tbl_FlowProApproval)", "Item", "a.ItemCode", "a.CustomerPartNo", this, "where", "Item Code", "Customer Part No", "Desc", "a.ItemName", "Item Name", "a.uom", "UOM", "", "", "", "", "", "", "", 0, "");
                    }

                    else
                    {
                        SW.SWComSearch("select  distinct a.ItemCode,a.CustomerPartNo,a.ItemName,a.UOM   from  ViwItem a,Tbl_BOMApproval b where a.ItemCode=b.ItemCode and  a.MainGroup<>'FG'   and  a.ItemCode in (select distinct Itemcode  from Tbl_FlowProApproval)", "Item", "a.ItemCode", "a.CustomerPartNo", this, "where", "Item Code", "Customer Part No", "Desc", "a.ItemName", "Item Name", "a.uom", "UOM", "", "", "", "", "", "", "", 0, "");
                    }
                    break;

                    case "ProdItem":
                       if (!string.IsNullOrEmpty(TxtSJobcard.Text))
                       {
                           String query = "SELECT distinct  A.ItemCode,B.ItemName,b.CustomerPartNo FROM Tbl_JobCard A,Tbl_ItemHd B where A.ItemCode=B.ItemCode and A.JobCardNo ='" + TxtSJobcard.Text + "' and A.AccYear='" + MdlAuto.StrAccYear + "' and A.ProductType = '" + CmbSPrdType.Text + "'";
                           SW.SWComSearch(query, "ProdItem", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                       }
                       else
                       {
                           String query = "SELECT distinct A.ItemCode,B.ItemName,b.CustomerPartNo FROM Tbl_JobCard A,Tbl_ItemHd B where A.ItemCode=B.ItemCode and A.AccYear='" + MdlAuto.StrAccYear + "' and A.ProductType = '" + CmbSPrdType.Text + "'";
                           SW.SWComSearch(query, "ProdItem", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");

                       }
                       break;

                    case "SCPO":
                       SW.SWComSearch("select PoNo,PoDt,ItemCode  from ViwScPoPnd  where LocationCode='" + TxtLocationCode.Text + "' and Itemcode='" + TxtItemCode.Text + "'  ", "SCPO", "PoNo", "PODt", this, "where", "PurchaseOrder No", "PurcaseOrder Date", "Desc", "ItemCode", "Item Code", "", "", "", "", "", "", "", "", "", 0, "");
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
                    
                    case "JobCard":
                        TxtSJobcard.Text = FrmView.listvar;
                        break;
                    case "Customer":
                        TxtCust.Text = FrmView.listvar;
                        TxtCustName.Text = FrmView.ListSubVar;                    
                        break;                 
                        
                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        CmbProdType.Text = "FG";
                        CmbProdType.Enabled = true;
                        cboLocationType.Text = "Inhouse";
                        cboLocationType.Enabled = true;
                        CmbJobType.Text = "Manufacturing";
                        CmbJobType.Enabled = true;
                        TxtJobOrderNo.Focus();
                        break;

                    case "ProdItem":
                        TxtSItem.Text = FrmView.listvar;
                        TxtSItemName.Text = FrmView.ListSubVar;
                        break;

                    case "JobOrder":
                        TxtJobOrderNo.Text = FrmView.listvar.Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length));
                        TxtJobOrderDate.Text = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                        TxtItemCode.Text = FrmView.ListSubVar1;
                        TxtItemName.Text = FrmView.ListSubVar2;
                        TXtcustPartNo.Text = FrmView.ListSubVar3;
                        TxtCust.Text = SW.SWGet_Name("CustomerCode", "Tbl_JobOrderDt", "GrdJobOrderNo", FrmView.listvar);
                        TxtCustName.Text = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", TxtCust.Text);
                        TxtGroupcode.Text = SW.SWGet_Name("SubGroup", "ViwJobCardPnd", "SubAssJobCardNo", FrmView.listvar);
                        TxtGroupname.Text = SW.SWGet_Name("SubGroupName", "Tbl_ItemSubGroup", "SubGroupCode", TxtGroupcode.Text);
                        TxtUom.Text = SW.SWGet_Name("UOM", "Tbl_ItemHd", "ItemCode", TxtItemCode.Text);
                        TxtJobOrderQty.Text = SW.SWGet_Name("Quantity", "ViwJobCardPnd", "SubAssJobCardNo", FrmView.listvar);
                        if (CmbProdType.Text == "FG")
                        {
                            TxtStockQty.Text = SW.SWGet_SumQty("Quantity", "Tbl_FinalStock", "ItemCode", TxtItemCode.Text);
                        }
                        else if (CmbProdType.Text == "Sub Assembly")
                        {
                            TxtStockQty.Text = SW.SWGet_SumQty("Quantity", "Tbl_partstock", "ItemCode", TxtItemCode.Text);
                        }
                        TxtJobQty.Focus();
                        TxtJobOrderQty.ReadOnly = true;
                        SubAssemblyFillGrid();
                         
                        DataTable Dtbom = new DataTable();
                        Dtbom = BL.BOMApprovalSelect("Bomtest", TxtItemCode.Text, 0);
                        if (Convert.ToInt16(Dtbom.Rows[0][0]) <=0)
                        {
                            MessageBox.Show("Please Enter The BOM ", SW.strCompanyName);
                            return;
                            DeleteFun();
                        }

                        DataTable DT = new DataTable();
                        DT = BL.BOMApprovalSelect("BomRevision", TxtItemCode.Text, 0);
                        if (DT.Rows.Count > 0)
                        {
                            MessageBox.Show("This Item Bom Approval Pending ,Bom Revision No : '" + DT.Rows[0]["Reason"].ToString() + "' ", SW.strCompanyName);
                            return;
                        }

                        break;

                    case "JobOrderLoose":
                        TxtJobOrderNo.Text = FrmView.listvar.Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length));
                        TxtJobOrderDate.Text = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                        txtLooseFgCode.Text = FrmView.ListSubVar1;
                        TxtItemCode.Focus();
                        SW.SWExecuteQuery("Delete From Tbl_PndLooseItem where LocationCode='" + TxtLocationCode.Text + "' and JobOrderNo='" + TxtLocationCode.Text+""+TxtJobOrderNo.Text + "' and FgCode='" + txtLooseFgCode.Text + "' ");
                        BL.JobCardLooseItemSelect(txtLooseFgCode.Text, TxtLocationCode.Text,TxtLocationCode.Text+""+ TxtJobOrderNo.Text, txtLooseFgCode.Text);                        
                        
                        break;

                    case "Item":

                        #region Old Code
                        //TxtItemCode.Text = FrmView.listvar;
                        //TxtItemName.Text = FrmView.ListSubVar;
                        //TxtJobOrderQty.Text = FrmView.ListSubVar1;
                        //TxtUom.Text = FrmView.ListSubVar2;
                        //TxtGroupcode.Text = SW.SWGet_Name("SubGroup", "Tbl_ItemHd", "ItemCode", TxtItemCode.Text);
                        //TxtGroupname.Text = SW.SWGet_Name("SubGroupName", "Tbl_ItemSubGroup", "SubGroupCode", TxtGroupcode.Text);
                        //TxtJobOrderQty.ReadOnly = true;
                        //TxtJobQty.ReadOnly = false;
                        //TxtJobQty.Focus();
                        //SubAssemblyFillGrid();
                        #endregion

                        TxtItemCode.Text = FrmView.listvar;
                        TXtcustPartNo.Text = FrmView.ListSubVar;
                        TxtItemName.Text = FrmView.ListSubVar1;
                        TxtUom.Text = FrmView.ListSubVar2;
                        TxtGroupcode.Text = SW.SWGet_Name("SubGroup", "Tbl_ItemHd", "ItemCode", TxtItemCode.Text);
                        TxtGroupname.Text = SW.SWGet_Name("SubGroupName", "Tbl_ItemSubGroup", "SubGroupCode", TxtGroupcode.Text);
                        TxtJobOrderQty.ReadOnly = false;
                        TxtJobOrderQty.Text = "0";
                        TxtJobQty.ReadOnly = false;
                        TxtJobQty.Focus();
                        TxtJobOrderQty.Text = "0";
                        if (cboLocationType.Text == "Subcontractor")
                        {
                            GBScPoDetails.Visible = true;
                            GBSADetails.Visible = false;
                            SubAssemblyFillGridSC();
                            
                        }
                        else
                        {
                            GBScPoDetails.Visible = false;
                            GBSADetails.Visible = true;
                            if (CmbJobCardType.Text != "Open Jobcard")
                            {
                                SubAssemblyFillGrid();
                            }
                        }
                        DataTable dt = new DataTable();
                        dt = BL.BOMApprovalSelect("Bomtest", TxtItemCode.Text, 0);
                        if (Convert.ToInt16(dt.Rows[0][0]) <= 0)
                        {
                            MessageBox.Show("Please Enter The BOM ", SW.strCompanyName);
                            return;
                            DeleteFun();
                        }

                        DataTable DT2 = new DataTable();
                        DT2 = BL.BOMApprovalSelect("BomRevision", TxtItemCode.Text, 0);
                        if (DT2.Rows.Count > 0)
                        {
                            MessageBox.Show("This Item Bom Approval Pending ,Bom Revision No : "+ DT2.Rows[0]["Reason"].ToString() +" " , SW.strCompanyName);
                            return;
                        }

                        break;


                    case "ItemSub":
                        TxtItemCode.Text = FrmView.ListSubVar;
                        TXtcustPartNo.Text = FrmView.ListSubVar1;
                        TxtItemName.Text = FrmView.ListSubVar2;
                        txtOpCode.Text = FrmView.ListSubVar3;
                        TxtJobOrderQty.Text = FrmView.ListSubVar4;
                        TxtUom.Text = FrmView.ListSubVar5;
                        TxtGroupcode.Text = SW.SWGet_Name("SubGroup", "Tbl_ItemHd", "ItemCode", TxtItemCode.Text);
                        TxtGroupname.Text = SW.SWGet_Name("SubGroupName", "Tbl_ItemSubGroup", "SubGroupCode", TxtGroupcode.Text);
                        txtScCode.Text = SW.SWGet_Name("PartyCode", "Tbl_VendorHd", "PartyName", FrmView.listvar);
                        string opNo = SW.SWGet_NameTwo("SINo", "Tbl_FlowProcessDt", "ItemCode", TxtItemCode.Text, "OpCode", txtOpCode.Text);
                        
                        if (opNo == "1")
                        {
                            txtItemType.Text = "Material";
                        }
                       else
                        {
                            txtItemType.Text = "Semi Finished";
                        }
                        
                        TxtJobOrderQty.ReadOnly = true;
                        TxtJobQty.ReadOnly = false;
                        TxtJobQty.Focus();
                        if (cboLocationType.Text == "Subcontractor")
                        {
                            GBScPoDetails.Visible = true;
                            GBSADetails.Visible = false;
                            SubAssemblyFillGridSC();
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobCard");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobCard");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobCard");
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
                        TxtJobOrderNo.Clear();
                        TxtJobOrderDate.Clear();
                        TxtItemCode.Clear();
                        TxtItemName.Clear();
                        TxtGroupcode.Clear();
                        TxtGroupname.Clear();
                        TxtUom.Clear();
                        TxtJobOrderQty.Clear();
                        TxtBuffQty.Clear();
                        TxtJobQty.Clear();
                        return;
                    }
                    else
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("JobWo");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobCard");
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

        public void DisplayDtTable(string JobCardNo)
        {
            try
            {
               // GrdSubAssemply.Rows.Clear();

                GridHeading();
                
                
                DataTable dt = BL.JobCardSelect("SelectDt", JobCardNo,"","","",CmbSPrdType.Text);
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {

                        #region Old Code

                        GrdSubAssemply.Rows.Add();
                        GrdSubAssemply.Rows[i].Cells[0].Value = dt.Rows[i]["SubAssJobCardNo"].ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length));
                        GrdSubAssemply.Rows[i].Cells[1].Value = dt.Rows[i]["ItemCode"].ToString();
                        GrdSubAssemply.Rows[i].Cells[2].Value = dt.Rows[i]["ItemName"].ToString();
                        GrdSubAssemply.Rows[i].Cells[4].Value = dt.Rows[i]["BOMQty"].ToString();
                        GrdSubAssemply.Rows[i].Cells[3].Value = dt.Rows[i]["UOM"].ToString();
                        GrdSubAssemply.Rows[i].Cells[5].Value = dt.Rows[i]["StockQty"].ToString();
                        GrdSubAssemply.Rows[i].Cells[6].Value = dt.Rows[i]["SAQty"].ToString();
                        GrdSubAssemply.Rows[i].Cells[7].Value = dt.Rows[i]["JobCardQty"].ToString();
                        GrdSubAssemply.Rows[i].Cells[8].Value = dt.Rows[i]["EqualItemCode"].ToString();
                        GrdSubAssemply.Rows[i].Cells[9].Value = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["EqualItemCode"].ToString());
                        GrdSubAssemply.Rows[i].Cells[10].Value = dt.Rows[i]["EqualStkQty"].ToString();
                        GrdSubAssemply.Rows[i].Cells[11].Value = dt.Rows[i]["EqualIssQty"].ToString();


                        #endregion

                        int Row1 = GridJobCardSA.Rows.Count;
                        GridJobCardSA[Row1 - 1, 1]  = dt.Rows[i]["SubAssJobCardNo"].ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length));

                        if (dt.Rows[i]["ItemLevel"].ToString() == "2")
                        {
                            GridJobCardSA[Row1 - 1, 2] ="  "+ dt.Rows[i]["ItemCode"].ToString();


                            CellStyle NewStyle3 = GridJobCardSA.Styles.Add("NewStyle3");
                            for (int i1 = 1; i1 < 19; i1++)
                            {
                                NewStyle3.ForeColor = System.Drawing.Color.DarkMagenta;
                                GridJobCardSA.SetCellStyle(Row1 - 1, i1, NewStyle3);
                            }
                            
                        }
                        else if (dt.Rows[i]["ItemLevel"].ToString() == "3")
                        {
                            GridJobCardSA[Row1 - 1, 2] ="    "+ dt.Rows[i]["ItemCode"].ToString();

                            CellStyle NewStyle4 = GridJobCardSA.Styles.Add("NewStyle4");
                            for (int i2 = 1; i2 < 19; i2++)
                            {
                                NewStyle4.ForeColor = System.Drawing.Color.DarkGreen;
                                GridJobCardSA.SetCellStyle(Row1 - 1, i2, NewStyle4);
                            }


                        }
                        else if (dt.Rows[i]["ItemLevel"].ToString() == "4")
                        {
                            GridJobCardSA[Row1 - 1, 2] = "      " + dt.Rows[i]["ItemCode"].ToString();


                            CellStyle NewStyle5 = GridJobCardSA.Styles.Add("NewStyle5");
                            for (int i5 = 1; i5 < 19; i5++)
                            {
                                NewStyle5.ForeColor = System.Drawing.Color.DarkOliveGreen;
                                GridJobCardSA.SetCellStyle(Row1 - 1, i5, NewStyle5);
                            }
                        }
                        else if (dt.Rows[i]["ItemLevel"].ToString() == "5")
                        {
                            GridJobCardSA[Row1 - 1, 2] = "        " + dt.Rows[i]["ItemCode"].ToString();

                            CellStyle NewStyle6 = GridJobCardSA.Styles.Add("NewStyle6");
                            for (int i6 = 1; i6 < 19; i6++)
                            {
                                NewStyle6.ForeColor = System.Drawing.Color.DarkOrange;
                                GridJobCardSA.SetCellStyle(Row1 - 1, i6, NewStyle6);
                            }
                        }
                        else
                        {
                            GridJobCardSA[Row1 - 1, 2] = dt.Rows[i]["ItemCode"].ToString();
                        }

                        GridJobCardSA[Row1 - 1, 3] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["ItemCode"].ToString());
                        GridJobCardSA[Row1 - 1, 6] = dt.Rows[i]["BOMQty"].ToString();
                        GridJobCardSA[Row1 - 1, 4] = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["ItemCode"].ToString());
                        GridJobCardSA[Row1 - 1, 5] = dt.Rows[i]["UOM"].ToString();
                        GridJobCardSA[Row1 - 1, 7] = dt.Rows[i]["StockQty"].ToString();
                        GridJobCardSA[Row1 - 1, 8] = dt.Rows[i]["ReservedQty"].ToString();
                        GridJobCardSA[Row1 - 1, 9] = dt.Rows[i]["SAQty"].ToString();
                        GridJobCardSA[Row1 - 1, 10] = dt.Rows[i]["JobCardQty"].ToString();
                        GridJobCardSA[Row1 - 1, 11] = dt.Rows[i]["EqualItemCode"].ToString();
                        GridJobCardSA[Row1 - 1, 12] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["EqualItemCode"].ToString());
                        GridJobCardSA[Row1 - 1, 13] = dt.Rows[i]["EqualStkQty"].ToString();
                        GridJobCardSA[Row1 - 1, 14] = dt.Rows[i]["EqualIssQty"].ToString();

                        GridJobCardSA[Row1 - 1, 15] = dt.Rows[i]["Norms"].ToString();
                        GridJobCardSA[Row1 - 1, 16] = dt.Rows[i]["ItemLevel"].ToString();
                        GridJobCardSA[Row1 - 1, 17] = dt.Rows[i]["ParentCode"].ToString();
                        GridJobCardSA[Row1 - 1, 18] = dt.Rows[i]["ParentJobcard"].ToString();
                        GridJobCardSA[Row1 - 1, 19] = dt.Rows[i]["MaterialType"].ToString();

                        GridJobCardSA.Rows.Add();

                        GridJobCardSA.AutoSizeCols();

                    }
                    SW.SWRowHeaderNocomp(GridJobCardSA);
                    GridJobCardSA.Cols[0].Width =30;
                    GridJobCardSA.Rows[0].Height =35;
                }



                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        public void DisplayPOTable(string JobCardNo)
        {
            try
            {
                GridHeadingScPoDetails();

                DataTable dt = BL.JobCardSelect("SelectPODetails", JobCardNo, "", "", "",CmbSPrdType.Text);
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        int Row1 = GrdScPoDetails.Rows.Count;
                        GrdScPoDetails[Row1 - 1, 1] = dt.Rows[i]["PoNo"].ToString();
                        GrdScPoDetails[Row1 - 1, 2] = GrdScPoDetails[Row1 - 1, 2] = Convert.ToDateTime(SW.SWGet_Name("PoDt", "Tbl_ScPoHD", "PoNo",dt.Rows[i]["PoNo"].ToString())).ToString("dd/MM/yyyy");
                        GrdScPoDetails[Row1 - 1, 3] = dt.Rows[i]["ItemCode"].ToString();
                        GrdScPoDetails[Row1 - 1, 4] = SW.SWGet_Name("ItemName", "ViwItemAllDetails", "ItemCode", dt.Rows[i]["ItemCode"].ToString());
                        GrdScPoDetails[Row1 - 1, 5] = dt.Rows[i]["OpCode"].ToString();
                        GrdScPoDetails[Row1 - 1, 6] = dt.Rows[i]["PendingQty"].ToString();
                        GrdScPoDetails[Row1 - 1, 7] = dt.Rows[i]["BomQty"].ToString();
                        GrdScPoDetails[Row1 - 1, 8] = dt.Rows[i]["JobCardQty"].ToString();
                        GrdScPoDetails.Rows.Add();
                  
                    }
                    GrdScPoDetails.AutoSizeCols();
                    SW.SWRowHeaderNocomp(GrdScPoDetails);
                    GrdScPoDetails.Cols[0].Width = 30;
                    GrdScPoDetails.Rows[0].Height = 35;
                    GrdScPoDetails.Cols[5].Visible = false;
                }




            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        public void DisplayHeaderTable(String JobCardNo, String Type)
        {
            try
            {
                DataTable DT = new DataTable();
                DT = BL.JobCardSelect("Select", JobCardNo,"","","",CmbSPrdType.Text);
                if (DT.Rows.Count > 0)
                {
                    for (int i = 0; i < DT.Rows.Count; i++)
                    {
                        if (Convert.ToString(DT.Rows[i]["JobCardDate"]) == "")
                        {
                            TxtJobdate.Text = "";
                        }
                        else
                        {
                            TxtJobdate.Text = Convert.ToDateTime(DT.Rows[i]["JobCardDate"]).ToString("dd/MM/yyyy");
                        }
                        if (Convert.ToString(DT.Rows[i]["JobOrderDate"]) == "")
                        {
                            TxtJobOrderDate.Text = "";
                        }
                        else
                        {
                            TxtJobOrderDate.Text = Convert.ToDateTime(DT.Rows[i]["JobOrderDate"]).ToString("dd/MM/yyyy");
                        }
                        CmbJobCardType.Text = DT.Rows[i]["JobCardOpenType"].ToString();
                        TxtItemCode.Text = DT.Rows[i]["ItemCode"].ToString();
                        TXtcustPartNo.Text = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", DT.Rows[i]["ItemCode"].ToString());
                       // TxtItemName.Text = DT.Rows[i]["ItemName"].ToString();
                        TxtItemName.Text = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DT.Rows[i]["ItemCode"].ToString());
                        TxtGroupcode.Text = DT.Rows[i]["GroupCode"].ToString();
                        TxtGroupname.Text = DT.Rows[i]["GroupName"].ToString();
                        CmbProdType.Text = DT.Rows[i]["ProductType"].ToString();
                        TxtBuffQty.Text = DT.Rows[i]["BuffQty"].ToString();
                        TxtJobOrderQty.Text = DT.Rows[i]["JobOrderQty"].ToString();
                        TxtUom.Text = DT.Rows[i]["Uom"].ToString();
                        TxtJobQty.Text = DT.Rows[i]["JobCardQty"].ToString();
                        TxtTotQty.Text = DT.Rows[i]["TotalQty"].ToString();
                        TxtBalJOQty.Text = DT.Rows[i]["BalanceJobOrdQty"].ToString();
                   
                        txtLooseFgCode.Text = DT.Rows[i]["LFGCode"].ToString();
                        ChkSemiFinished.Enabled = false;
                        if (DT.Rows[i]["SFToComponent"].ToString() == "1")
                        {
                            ChkSemiFinished.Checked = true;
                        }
                        else
                        {
                            ChkSemiFinished.Checked = false;
                        }
                        cboLocationType.Text = DT.Rows[i]["LocationType"].ToString();

                        chkJobCardClose.Visible = true;
                        chkJobCardClose.Enabled = true;
                        if (DT.Rows[i]["JobCardClose"].ToString() == "1")
                        {
                            chkJobCardClose.Checked = true;
                            chkJobCardClose.Enabled = false;
                        }
                        else
                        {
                            chkJobCardClose.Checked = false;
                        }

                        txtJCNo.Text = DT.Rows[i]["JCNo"].ToString();
                        txtOpCode.Text = DT.Rows[i]["OpCode"].ToString();
                        txtItemType.Text = DT.Rows[i]["ItemType"].ToString();
                        txtScCode.Text = DT.Rows[i]["ScCode"].ToString();
                        txtJCNo.Text = DT.Rows[i]["JCNo"].ToString();
                        CmbJobType.Text = DT.Rows[i]["JobCardType"].ToString();
                        TxtCust.Text = DT.Rows[i]["CustCode"].ToString();
                        txtRemarks.Text = DT.Rows[i]["Remarks"].ToString();
                        TxtCustName.Text = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", TxtCust.Text);
                        TxtStockQty.Text = DT.Rows[i]["StockQty"].ToString();
                        ChkSemiFinished.Enabled = false;
                        cboLocationType.Enabled = false;
                        CmbJobType.Enabled = false;
                        CmbProdType.Enabled = false;
                        BtnSubmit.Enabled = true;
                        //CmbJobCardType.Text = DT.Rows[i]["JobCardOpenType"].ToString();
                        if (CmbProdType.Text != "FG")
                        {
                            CmbJobType.Visible = true;
                          
                        }
                        else
                        {
                           
                            CmbJobType.Visible = true;
                        }
                        if (CmbJobType.Text == "Labour")
                        {
                            TxtCustName.Visible = true;
                            lblcust.Visible = true;
                        }
                        else
                        {
                            TxtCustName.Visible = true;
                            lblcust.Visible = true;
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

        private void TxtBuffQty_TextChanged(object sender, EventArgs e)
        {
            try
            {
                Digit();
                if (TxtBuffQty.Text != "")
                {
                    if (TxtJobQty.Text != "")
                    {
                        Double total, BuffQty;
                        BuffQty = Convert.ToDouble(TxtBuffQty.Text) * Convert.ToDouble(TxtJobOrderQty.Text) / 100;
                        total = Convert.ToDouble(TxtJobQty.Text) + BuffQty;
                        TxtTotQty.Text = total.ToString();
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
                //int keyascii = 0;
                //keyascii = Convert.ToInt32(e.KeyChar);
                //if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                //{
                //    if (SW.SWDateChar(keyascii) != 0)
                //    {
                //        e.Handled = true;
                //        SW.SWDate(keyascii, TxtJobdate);
                //    }
                //    else
                //    {
                //        e.Handled = true;
                //    }
                //}
                //else
                //{
                //    e.Handled = false;
                //}

                e.Handled = true;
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
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        e.Handled = true;
                        SW.SWDate(keyascii, TxtJobOrderDate);
                    }
                    else
                    {
                        e.Handled = true;
                    }

                    {
                        e.Handled = false;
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
                //    if (SW.EntryDtChkGrt("Schedule Date", Convert.ToDateTime(TxtJobdate.Text), Convert.ToDateTime(TxtSchdate.Text), "JobCard Date") == false)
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
                TxtJobOrderDate.Text = Convert.ToDateTime(Dtp3.Text).ToString("dd/MM/yyyy");
                if (TxtJobOrderDate.Text != "")
                {
                    if (SW.EntryDtChkGrt("WO Date", Convert.ToDateTime(TxtJobdate.Text), Convert.ToDateTime(TxtJobOrderDate.Text), "JobCard Date") == false)
                    {
                        TxtJobOrderDate.Clear();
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

        private void FrmJobCard_KeyPress(object sender, KeyPressEventArgs e)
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
                       
                        TxtJobOrderNo.Clear();
                        TxtJobOrderDate.Clear();
                        TxtItemCode.Clear();
                        TxtItemName.Clear();
                        TxtGroupcode.Clear();
                        TxtGroupname.Clear();
                        TxtUom.Clear();
                        TxtJobOrderQty.Clear();
                        TxtBuffQty.Clear();
                        TxtJobQty.Clear();
                        return;
                    }
                    else
                    {
                        Callsearch("JobWo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobCard");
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
                //    if (SW.EntryDtChkGrt("Schedule Date", Convert.ToDateTime(TxtJobdate.Text), Convert.ToDateTime(TxtSchdate.Text), "JobCard Date") == false)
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
                if (TxtJobOrderDate.Text.Length < 10)
                {
                    SW.IsDate(TxtJobOrderDate.Text);
                    TxtJobOrderDate.Clear();
                }
                else if (TxtJobOrderDate.Text != "")
                {
                    if (SW.EntryDtChkGrt("WO Date", Convert.ToDateTime(TxtJobdate.Text), Convert.ToDateTime(TxtJobOrderDate.Text), "JobCard Date") == false)
                    {
                        TxtJobOrderDate.Clear();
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
                if (TxtJobno.Text != "")
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        if (SW.ChkRepeatData("Tbl_JobCard", "JobCardNo",TxtLocationCode.Text + TxtJobno.Text + "/" + TxtAccyear.Text) == false)
                        {
                            TxtJobno.Text = "";
                            TxtJobno.Focus();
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

        private void TxtBuffQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                
                SW.SWNumeric(Convert.ToString(TxtBuffQty.Text), e);
                if (SW.SWPercentChk(Convert.ToDouble(TxtBuffQty.Text)))
                {
                    TxtBuffQty.Text = "";
                    TxtBuffQty.Focus();
                }
                if (TxtBuffQty.Text != "")
                {
                    if (TxtJobQty.Text != "")
                    {
                        Double total, BuffQty;
                        BuffQty = Convert.ToDouble(TxtBuffQty.Text) * Convert.ToDouble(TxtJobOrderQty.Text) / 100;
                        total = Convert.ToDouble(TxtJobQty.Text) + BuffQty;
                        TxtTotQty.Text = total.ToString();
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
                SW.SWNumeric(TxtJobOrderQty.Text, e);

                 
                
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
                SW.SWNumeric(TxtJobQty.Text, e);


                if (TxtBuffQty.Text != "" &&  CmbProdType.Text=="FG" )
                {
                    if (TxtJobQty.Text != "")
                    {
                        Double total, BuffQty;
                        BuffQty = Convert.ToDouble(TxtBuffQty.Text) * Convert.ToDouble(TxtJobOrderQty.Text) / 100;
                        total = Convert.ToDouble(TxtJobQty.Text) + BuffQty;
                        TxtTotQty.Text = total.ToString();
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
                
                if (TxtBuffQty.Text == "")
                {
                    TxtBuffQty.Text = "0";
                }
                if (TxtJobQty.Text == "")
                {
                    TxtJobQty.Text = "0";
                }

                Digit();


                if (TxtBuffQty.Text != "")
                {
                    if (TxtJobQty.Text != "")
                    {
                        DataTable DTSubAssembly = new DataTable();
                        Double total, BuffQty, BalJOQty, BomGrdQty;
                        BuffQty = Convert.ToDouble(TxtBuffQty.Text) * Convert.ToDouble(TxtJobOrderQty.Text) / 100;

                        if (CmbProdType.Text == "FG" && Convert.ToDouble(TxtJobQty.Text) > Convert.ToDouble(TxtJobOrderQty.Text) && CmbJobCardType.Text != "Open Jobcard" )
                        {
                            MessageBox.Show("JobCard Quantity Should not Greater then JobOrder Quantity", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                            TxtJobQty.Text = "0";
                            TxtTotQty.Text = BuffQty.ToString("F4");
                            TxtJobQty.Focus();
                        }
                        if (CmbProdType.Text == "NPD" && Convert.ToDouble(TxtJobQty.Text) > Convert.ToDouble(TxtJobOrderQty.Text) && CmbJobCardType.Text != "Open Jobcard")
                        {
                            MessageBox.Show("JobCard Quantity Should not Greater then JobOrder Quantity", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                            TxtJobQty.Text = "0";
                            TxtTotQty.Text = BuffQty.ToString("F4");
                            TxtJobQty.Focus();
                        }
                        
                        
                        if ( Convert.ToDouble(TxtJobQty.Text) >0)
                        {
                            BalJOQty = Convert.ToDouble(TxtJobOrderQty.Text) - Convert.ToDouble(TxtJobQty.Text);
                            TxtBalJOQty.Text = BalJOQty.ToString();
                            total = Convert.ToDouble(TxtJobQty.Text) + BuffQty;
                            TxtTotQty.Text = total.ToString("F4");
                            DTSubAssembly = BL.JobCardSelect("FillSubAssembly", TxtItemCode.Text,"","","",CmbSPrdType.Text);
                            
                            for (int i = 0; i <GridJobCardSA.Rows.Count-1; i++)
                            {

                                #region OldCode

                               //// BomGrdQty = Convert.ToDouble(TxtJobQty.Text) * Convert.ToDouble(DTSubAssembly.Rows[i]["BOMQty"].ToString());
                               // BomGrdQty = Convert.ToDouble(TxtJobQty.Text) * Convert.ToDouble(GrdSubAssemply.Rows[i].Cells[4].Value);
                               // GrdSubAssemply.Rows[i].Cells[4].Value = BomGrdQty.ToString();
                               // if (GrdSubAssemply.Rows[i].Cells[4].Value != null && GrdSubAssemply.Rows[i].Cells[5].Value != null)
                               // {
                               //     Double BOmQty, StkQty, JobCardQty = 0;
                               //     BOmQty = Convert.ToDouble(GrdSubAssemply.Rows[i].Cells[4].Value);
                               //     StkQty = Convert.ToDouble(GrdSubAssemply.Rows[i].Cells[5].Value);
                               //     if (BOmQty >= StkQty)
                               //     {
                               //         JobCardQty = BOmQty - StkQty;
                               //     }
                               //     GrdSubAssemply.Rows[i].Cells[7].Value = Convert.ToString(JobCardQty);
                               // }
                                #endregion

                                BomGrdQty = Convert.ToDouble(TxtJobQty.Text) * Convert.ToDouble(GridJobCardSA[i+1,15]);
                  
                                //if (Convert.ToString(GridJobCardSA[i+1, 15]) == "1")
                                //{
                                    GridJobCardSA[i + 1, 6] = BomGrdQty.ToString("F4");
                                
                                    if (GridJobCardSA[i + 1, 6] != null && GridJobCardSA[i + 1, 7] != null)
                                    {
                                        Double BOmQty, StkQty, JobCardQty = 0;
                                        BOmQty = Convert.ToDouble(GridJobCardSA[i + 1, 6]);
                                        StkQty = Convert.ToDouble(GridJobCardSA[i+1,7]);
                                        if (BOmQty >= StkQty)
                                        {
                                            JobCardQty = BOmQty - StkQty;
                                        }

                                        GridJobCardSA[i + 1, 10] = Convert.ToString(BOmQty.ToString("F4"));
                                    }
                                //}
                                //else
                                //{

                                //    GridJobCardSA[i+1, 6] = "0.0";
                                //    GridJobCardSA[i + 1, 6] = BomGrdQty.ToString("F4");
                                //}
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

        private void TxtJobQty_TextChanged(object sender, EventArgs e)
        {
             try
            {
                Digit();
                if (TxtJobOrderQty.Text == "") TxtJobOrderQty.Text = "0";
                if ((TxtBuffQty.Text != "" && CmbProdType.Text == "FG"  && CmbJobCardType.Text != "Open Jobcard"))
                {
                    if (TxtJobQty.Text != "")
                    {
                        Double total, BuffQty, BalJOQty;
                        BuffQty = Convert.ToDouble(TxtBuffQty.Text) * Convert.ToDouble(TxtJobOrderQty.Text) / 100;
                        if (Convert.ToDouble(TxtJobOrderQty.Text) >= Convert.ToDouble(TxtJobQty.Text))
                        {
                            BalJOQty = Convert.ToDouble(TxtJobOrderQty.Text) - Convert.ToDouble(TxtJobQty.Text);
                            TxtBalJOQty.Text = BalJOQty.ToString();
                            total = Convert.ToDouble(TxtJobQty.Text) + BuffQty;
                            TxtTotQty.Text = total.ToString();
                        }
                        else
                        {
                            if (CmbProdType.Text != "Loose")
                            {
                                if (CmbProdType.Text == "FG" || CmbProdType.Text == "Sub Assembly" && Convert.ToDouble(TxtJobQty.Text) > Convert.ToDouble(TxtJobOrderQty.Text) && CmbJobCardType.Text != "Open Jobcard")
                                {
                                    MessageBox.Show("JobCard Quantity Should not Greater then JobOrder Quantity", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    TxtJobQty.Text = "0";
                                    TxtJobQty.Focus();
                                    TxtTotQty.Text = BuffQty.ToString();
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

        private void TxtBuffQty_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtBuffQty.Text != "")
                {
                    if (SW.SWPercentChk(Convert.ToDouble(TxtBuffQty.Text)))
                    {
                        TxtBuffQty.Text = "";
                        TxtBuffQty.Focus();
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
                if (TxtBuffQty.Text == "")
                {
                    TxtBuffQty.Text = "0";
                }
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

        private void FrmJobCard_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("Production", "Job Card");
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

        private void JobSch()
        {
            try
            {
                DataTable DtData = new DataTable();
                DataTable DtAllocate = new DataTable();
                DataRow DRow1;
                DtData.Columns.Add(new DataColumn("PartCode", typeof(string)));
                DtData.Columns.Add(new DataColumn("SchNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("Pono", typeof(string)));
                DtData.Columns.Add(new DataColumn("SchQty", typeof(string)));

                String PartCode, SchNo, Pono, SchQty;
                DataSet DS = new DataSet();
                //String StrSql = "select PartCode,SchNo,Pono,SchQty from ViwSchAmd where SchNo='" + Convert.ToString(TxtSchno.Text) + "' AND CustCode='" + TxtCustcode.Text + "' and PartCode='" + FrmView.ListSubVar3 + "' and SchQty>0";
                //SDA.Fill(DS, "ViwSchAmd");
                int row = DS.Tables[0].Rows.Count;
                int a = 0;
                while (a < row)
                {
                    if (DS.Tables[0].Rows[a]["PartCode"] == DBNull.Value)
                    {
                        PartCode = "";
                    }
                    else
                    {
                        PartCode = Convert.ToString(DS.Tables[0].Rows[a]["PartCode"].ToString());
                    }
                    if (DS.Tables[0].Rows[a]["SchNo"] == DBNull.Value)
                    {
                        SchNo = "";
                    }
                    else
                    {
                        SchNo = Convert.ToString(DS.Tables[0].Rows[a]["SchNo"].ToString());
                    }
                    if (DS.Tables[0].Rows[a]["Pono"] == DBNull.Value)
                    {
                        Pono = "";
                    }
                    else
                    {
                        Pono = Convert.ToString(DS.Tables[0].Rows[a]["Pono"].ToString());
                    }
                    if (DS.Tables[0].Rows[a]["SchQty"] == DBNull.Value)
                    {
                        SchQty = "";
                    }
                    else
                    {
                        SchQty = Convert.ToString(DS.Tables[0].Rows[a]["SchQty"].ToString());
                    }
                    DRow1 = DtData.NewRow();
                    DRow1["PartCode"] = PartCode;
                    DRow1["SchNo"] = SchNo;
                    DRow1["Pono"] = Pono;
                    DRow1["SchQty"] = SchQty;
                    DtData.Rows.Add(DRow1);
                    DtAllocate = DtData;
                    a++;
                }

                Con = SW.SwotConnection();
                String StrSql1 = "Delete from Tbl_JobBomSch";
                DataSet DS1 = new DataSet();
                SqlDataAdapter SDA1 = new SqlDataAdapter(StrSql1, Con);
                SDA1.Fill(DS1, "Tbl_JobBomSch");

                for (int i = 0; i < DtData.Rows.Count; i++)
                {
                    String GroupCode = SW.SWGet_Name("TypeCode", "ViwMaterial", "PartNo", DtData.Rows[i]["PartCode"].ToString());
                    String MatName = SW.SWGet_Name("PartName", "ViwSchAmd", "PartCode", DtData.Rows[i]["PartCode"].ToString());
                    Con = SW.SwotConnection();
                    String StrSql2 = "INSERT INTO Tbl_JobBomSch(AssCode,GroupCode,PartCode,PartName,SchNo,WONO,PCode,PQty) VALUES ('" + DtData.Rows[i]["PartCode"].ToString() + "','" + GroupCode + "','" + DtData.Rows[i]["PartCode"].ToString() + "','" + MatName + "','" + DtData.Rows[i]["SchNo"].ToString() + "','" + DtData.Rows[i]["Pono"].ToString() + "','" + DtData.Rows[i]["PartCode"].ToString() + "','" + DtData.Rows[i]["SchQty"].ToString() + "' )";
                    DataSet DS2 = new DataSet();
                    SqlDataAdapter SDA2 = new SqlDataAdapter(StrSql2, Con);
                    SDA2.Fill(DS, "Tbl_JobBomSch");

                    Con = SW.SwotConnection();
                    String StrSql3 = "EXEC JobCardBomSch '" + DtData.Rows[i]["PartCode"].ToString() + "','" + DtData.Rows[i]["PartCode"].ToString() + "','" + DtData.Rows[i]["SchNo"].ToString() + "','" + DtData.Rows[i]["Pono"].ToString() + "','" + DtData.Rows[i]["SchQty"].ToString() + "'";
                    DataSet DS3 = new DataSet();
                    SqlDataAdapter SDA3 = new SqlDataAdapter(StrSql3, Con);
                    SDA2.Fill(DS, "JobCardBomSch");
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void JobWo()
        {
            try
            {
                DataTable DtData = new DataTable();
                DataTable DtAllocate = new DataTable();
                DataRow DRow1;
                DtData.Columns.Add(new DataColumn("PartCode", typeof(string)));
                DtData.Columns.Add(new DataColumn("WoNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("Qty", typeof(string)));
                String PartCode, WoNo, Qty;
                Con = SW.SwotConnection();
                String StrSql = "select PartCode,WoNo,Qty from ViwWoamd where CustCode";
                DataSet DS = new DataSet();
                SqlDataAdapter SDA = new SqlDataAdapter(StrSql, Con);
                SDA.Fill(DS, "ViwWoamd");
                int row = DS.Tables[0].Rows.Count;
                int a = 0;
                while (a < row)
                {
                    if (DS.Tables[0].Rows[a]["PartCode"] == DBNull.Value)
                    {
                        PartCode = "";
                    }
                    else
                    {
                        PartCode = Convert.ToString(DS.Tables[0].Rows[a]["PartCode"].ToString());
                    }
                    if (DS.Tables[0].Rows[a]["WoNo"] == DBNull.Value)
                    {
                        WoNo = "";
                    }
                    else
                    {
                        WoNo = Convert.ToString(DS.Tables[0].Rows[a]["WoNo"].ToString());
                    }
                    if (DS.Tables[0].Rows[a]["Qty"] == DBNull.Value)
                    {
                        Qty = "";
                    }
                    else
                    {
                        Qty = Convert.ToString(DS.Tables[0].Rows[a]["Qty"].ToString());
                    }
                    DRow1 = DtData.NewRow();
                    DRow1["PartCode"] = PartCode;
                    DRow1["WoNo"] = WoNo;
                    DRow1["Qty"] = Qty;
                    DtData.Rows.Add(DRow1);
                    DtAllocate = DtData;
                    a++;
                }

                Con = SW.SwotConnection();
                String StrSql1 = "Delete from Tbl_JobBom";
                DataSet DS1 = new DataSet();
                SqlDataAdapter SDA1 = new SqlDataAdapter(StrSql1, Con);
                SDA1.Fill(DS1, "Tbl_JobBom");

                for (int i = 0; i < DtData.Rows.Count; i++)
                {
                    String GroupCode = SW.SWGet_Name("TypeCode", "ViwMaterial", "PartNo", DtData.Rows[i]["PartCode"].ToString());
                    String MatName = SW.SWGet_Name("PartName", "ViwWoamd", "PartCode", DtData.Rows[i]["PartCode"].ToString());
                    Con = SW.SwotConnection();
                    String StrSql2 = "INSERT INTO Tbl_JobBom(AssCode,GroupCode,PartCode,PartName,WONO,PCode,PQty) VALUES ('" + DtData.Rows[i]["PartCode"].ToString() + "','" + GroupCode + "','" + DtData.Rows[i]["PartCode"].ToString() + "','" + MatName + "','" + DtData.Rows[i]["WoNo"].ToString() + "','" + DtData.Rows[i]["PartCode"].ToString() + "','" + DtData.Rows[i]["Qty"].ToString() + "' )";
                    DataSet DS2 = new DataSet();
                    SqlDataAdapter SDA2 = new SqlDataAdapter(StrSql2, Con);
                    SDA1.Fill(DS2, "Tbl_JobBom");

                    Con = SW.SwotConnection();
                    String StrSql3 = "EXEC JobCardBom '" + DtData.Rows[i]["PartCode"].ToString() + "','" + DtData.Rows[i]["PartCode"].ToString() + "','" + DtData.Rows[i]["WoNo"].ToString() + "','" + DtData.Rows[i]["Qty"].ToString() + "'";
                    DataSet DS3 = new DataSet();
                    SqlDataAdapter SDA3 = new SqlDataAdapter(StrSql3, Con);
                    SDA1.Fill(DS3, "Tbl_JobBom");
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void TxtSJobcard_TextChanged(object sender, EventArgs e)
        {
            try
            {
                //GrdType.Rows.Clear();
                DataTable DT = new DataTable();
                DT = BL.JobCardSelect("Selectjob", TxtSJobcard.Text, MdlAuto.StrAccYear, TxtFrom.Text, TxtTo.Text, CmbSPrdType.Text);

                GrdType.DataSource = DT;
                SW.SWRowHeaderNo(GrdType);
                /*for (int i = 0; i < DT.Rows.Count; i++)
                {
                    GrdType.Rows.Add();
                    GrdType.Rows[i].Cells[0].Value = DT.Rows[i]["JobCardNo"].ToString();
                    GrdType.Rows[i].Cells[1].Value = Convert.ToDateTime(DT.Rows[i]["JobCardDate"]).ToString("dd/MM/yyyy");
                    GrdType.Rows[i].Cells[2].Value = DT.Rows[i]["JobOrderNo"].ToString();
                    GrdType.Rows[i].Cells[3].Value = DT.Rows[i]["ItemCode"].ToString();
                    GrdType.Rows[i].Cells[4].Value = DT.Rows[i]["ItemName"].ToString();
                    GrdType.Rows[i].Cells[5].Value = DT.Rows[i]["LocationCode"].ToString();
                    GrdType.Rows[i].Cells[6].Value = DT.Rows[i]["LocationName"].ToString();
                }*/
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
                DT = BL.JobCardSelect("FillGrid", "", MdlAuto.StrAccYear, TxtFrom.Text, TxtTo.Text, CmbSPrdType.Text);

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
                    GrdType.Rows[i].Cells[0].Value = DT.Rows[i]["JobCardNo"].ToString();
                    GrdType.Rows[i].Cells[1].Value = Convert.ToDateTime(DT.Rows[i]["JobCardDate"]).ToString("dd/MM/yyyy");
                    GrdType.Rows[i].Cells[2].Value = DT.Rows[i]["JobOrderNo"].ToString();
                    GrdType.Rows[i].Cells[3].Value = DT.Rows[i]["ItemCode"].ToString();
                    GrdType.Rows[i].Cells[4].Value = DT.Rows[i]["ItemName"].ToString();
                    GrdType.Rows[i].Cells[5].Value = DT.Rows[i]["LocationCode"].ToString();
                    GrdType.Rows[i].Cells[6].Value = DT.Rows[i]["LocationName"].ToString();
                }*/
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }         
        }

        private void FillGrid1()
        {
            try
            {
                //GrdType.Rows.Clear();
                DataTable DT = new DataTable();
                DT = BL.JobCardSelect("FillGrid1", "", MdlAuto.StrAccYear, TxtFrom.Text, TxtTo.Text, CmbSPrdType.Text);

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

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmJobCard_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsSales", "Parent", "JobCard", "MenuName", "Update", "Count", "2", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsSales", "Parent", "JobCard", "MenuName", "Delete", "Count", "2", "UserName", MdlAuto.StrUserName, "", "");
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
                        SW.SetFunctionalrights("Production", "Job Card");
                         
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        BtnSubmit.Enabled = true;
                        TxtLocationCode.Text = Convert.ToString(GrdType.CurrentRow.Cells[7].Value);
                        TxtLocationName.Text = Convert.ToString(GrdType.CurrentRow.Cells[8].Value);
                        string type = SW.SWGet_Name("ProductType", "Tbl_JobCard", "JobCardNo", Convert.ToString(GrdType.CurrentRow.Cells[2].Value));
                        string Optype = SW.SWGet_Name("JobCardOpenType", "Tbl_JobCard", "JobCardNo", Convert.ToString(GrdType.CurrentRow.Cells[2].Value));
                        TxtJobOrderNo.Text = "";
                        if ((type == "FG" || CmbProdType.Text == "Sub Assembly" )&& !string.IsNullOrEmpty(Convert.ToString(GrdType.CurrentRow.Cells[4].Value)) && Optype != "Open Jobcard" || type == "NPD" && !string.IsNullOrEmpty(Convert.ToString(GrdType.CurrentRow.Cells[4].Value)) && Optype != "Open Jobcard")
                        {
                            TxtJobOrderNo.Text = Convert.ToString(GrdType.CurrentRow.Cells[4].Value).Substring(Convert.ToUInt16(TxtLocationCode.Text.Length));
                        }


                        if (type == "FG" || CmbProdType.Text == "Sub Assembly" && Optype != "Open Jobcard" || type == "NPD" && Optype != "Open Jobcard")
                        {
                            //string spJobOrdNo = Convert.ToString(GrdType.CurrentRow.Cells[2].Value);
                            //string[] spsjobord;
                            //spsjobord = spJobOrdNo.Split("/".ToCharArray());
                            //string SplitJobOrdNo = spsjobord[0].ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.Length));
                            string sp = (Convert.ToString(GrdType.CurrentRow.Cells[2].Value));
                            string[] sps;
                            sps = sp.Split("/".ToCharArray());

                            if (sps.Length > 2)
                            {
                                //TxtJobno.Text = SplitJobOrdNo + "/" + sps[1].ToString();
                                TxtJobno.Text = Convert.ToString(sps[0].ToString()).Substring(Convert.ToUInt16(TxtLocationCode.Text.Length)) + "/" + sps[1].ToString();
                                TxtAccyear.Text = sps[2];
                            }
                            else
                            {
                                TxtJobno.Text = Convert.ToString(sps[0].ToString()).Substring(Convert.ToUInt16(TxtLocationCode.Text.Length));// +"/" + sps[1].ToString();
                                TxtAccyear.Text = sps[1];

                            }
                        }
                        else
                        {
                            string sp = (Convert.ToString(GrdType.CurrentRow.Cells[2].Value));
                            string[] sps;
                            sps = sp.Split("/".ToCharArray());
                            TxtJobno.Text = Convert.ToString(sps[0].ToString()).Substring(Convert.ToUInt16(TxtLocationCode.Text.Length)); ;
                            TxtAccyear.Text = sps[1];
                        }
                        DisplayHeaderTable(Convert.ToString(GrdType.CurrentRow.Cells[2].Value), "Select");
                        DisplayDtTable(Convert.ToString(GrdType.CurrentRow.Cells[2].Value));
                        DisplayPOTable(Convert.ToString(GrdType.CurrentRow.Cells[2].Value));
                        TbJobCard.SelectedTab = Add;

                         CmbProdType.Enabled = false;
                                            
                        
                        TxtJobOrderNo.Focus();

                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdType.CurrentCell.ColumnIndex == 1)
                    {
                        //MessageBox.Show("Delete not allowed", CompanyName);
                        //return;

                        SW.SetFunctionalrights("Production", "Job Card");
                        SW.SWFormButtonStatus(this, "Delete");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                       
                        if (SW.ChkReverseData("This Jobcard No", "Tbl_JobInitiationHd", "JobCardNo", Convert.ToString(GrdType.CurrentRow.Cells[2].Value), "", "", "Job Initiation Note"))
                        {
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.JobCardSelect("Delete", Convert.ToString(GrdType.CurrentRow.Cells[2].Value),"","","",CmbSPrdType.Text);
                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                if (StrDeleteErrorResult == "547")
                                {
                                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                }
                                else if (StrDeleteErrorResult == "No Error")
                                {
                                    MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    TxtSJobcard.Clear();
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

        private void TxtSJobcard_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("JobCard");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobCard");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void TxtSJobcard_Enter(object sender, EventArgs e)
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

        private void TxtSJobcard_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("JobCard");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobCard");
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

        private void TxtSJobcard_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("JobCard");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobCard");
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

        private void TxtSJobcard_Leave(object sender, EventArgs e)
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
                TxtSJobcard.Clear();
                TxtSItem.Clear();
                TxtSItemName.Clear();
                //FillGrid();
                TxtTo.Clear();
                TxtFrom.Text = "01/04/" + SW.AccountYear().Substring(0, 4);
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                FillGrid1();
                TxtSJobcard.Focus();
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

              //  #region Old  Code was hided removed 
                GrdSubAssemply.Rows.Clear();
                DataTable DTSubAssembly = new DataTable();
                DTSubAssembly = BL.JobCardSelect("FillSubAssembly", TxtItemCode.Text, TxtLocationCode.Text,"","","");
                for (int i = 0; i < DTSubAssembly.Rows.Count; i++)
                {
                    //GrdCodeGen();
                    GrdSubAssemply.Rows.Add();
                    GrdSubAssemply.Rows[i].Cells[0].Value = TxtJobno.Text + "-" + Convert.ToString(i + 1) + "/" + TxtAccyear.Text;
                    GrdSubAssemply.Rows[i].Cells[1].Value = DTSubAssembly.Rows[i]["ItemCode"].ToString();
                    GrdSubAssemply.Rows[i].Cells[2].Value = DTSubAssembly.Rows[i]["ItemName"].ToString();
                    GrdSubAssemply.Rows[i].Cells[4].Value = DTSubAssembly.Rows[i]["BOMQty"].ToString();
                    GrdSubAssemply.Rows[i].Cells[3].Value = DTSubAssembly.Rows[i]["UOM"].ToString();
                    GrdSubAssemply.Rows[i].Cells[5].Value = DTSubAssembly.Rows[i]["StockQty"].ToString();

                    if (Convert.ToString(GrdSubAssemply.Rows[i].Cells[4].Value) != "" && Convert.ToString(GrdSubAssemply.Rows[i].Cells[5].Value) != "")
                    {
                        Double BOmQty, StkQty, JobCardQty = 0;
                        BOmQty = Convert.ToDouble(GrdSubAssemply.Rows[i].Cells[4].Value);
                        StkQty = Convert.ToDouble(GrdSubAssemply.Rows[i].Cells[5].Value);
                        if (BOmQty >= StkQty)
                        {
                            JobCardQty = BOmQty - StkQty;
                        }
                        GrdSubAssemply.Rows[i].Cells[7].Value = Convert.ToString(JobCardQty);
                    }

                    GrdSubAssemply.Rows[i].Cells[8].Value = DTSubAssembly.Rows[i]["EqualItemCode"].ToString();
                    GrdSubAssemply.Rows[i].Cells[9].Value = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DTSubAssembly.Rows[i]["EqualItemCode"].ToString());
                    GrdSubAssemply.Rows[i].Cells[10].Value = DTSubAssembly.Rows[i]["EqalStkQty"].ToString();

                }

             //   #endregion

                GridHeading();

                DataTable DTLevel1 = new DataTable();
                DataTable DTLevel2 = new DataTable();
                DataTable DTLevel3 = new DataTable();
                DataTable DTLevel4 = new DataTable();
                DataTable DTLevel5 = new DataTable();

                DTLevel1 = BL.JobCardSelect("FillSubAssembly", TxtItemCode.Text, TxtLocationCode.Text,"","",CmbSPrdType.Text);
               
                for (int i = 0; i < DTLevel1.Rows.Count; i++)
                {                   
                    int Row1 = GridJobCardSA.Rows.Count;
                    GridJobCardSA[Row1-1,1] = TxtJobno.Text + "-" + Convert.ToString(Row1-1) + "/" + TxtAccyear.Text;
                    GridJobCardSA[Row1-1,2] = DTLevel1.Rows[i]["ItemCode"].ToString();
                    GridJobCardSA[Row1-1,3] = DTLevel1.Rows[i]["ItemName"].ToString();
                    GridJobCardSA[Row1 - 1, 4] = DTLevel1.Rows[i]["CustomerPartNo"].ToString();
                    GridJobCardSA[Row1-1,6] = DTLevel1.Rows[i]["BOMQty"].ToString();
                    GridJobCardSA[Row1-1,5] = DTLevel1.Rows[i]["UOM"].ToString();
                    GridJobCardSA[Row1-1,7] = DTLevel1.Rows[i]["StockQty"].ToString();
                    GridJobCardSA[Row1 - 1, 8] = DTLevel1.Rows[i]["ReservedQty"].ToString();
                    GridJobCardSA[Row1-1, 11] = DTLevel1.Rows[i]["EqualItemCode"].ToString();
                    GridJobCardSA[Row1-1, 12] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DTLevel1.Rows[i]["EqualItemCode"].ToString());
                    GridJobCardSA[Row1-1, 13] = DTLevel1.Rows[i]["EqalStkQty"].ToString();
                    GridJobCardSA[Row1-1, 15] = DTLevel1.Rows[i]["BOMQty"].ToString();
                    GridJobCardSA[Row1 - 1, 16] = "1";
                    GridJobCardSA[Row1 - 1, 17] = TxtItemCode.Text;
                    GridJobCardSA[Row1 - 1, 18] = TxtLocationCode.Text +""+ TxtJobno.Text + "/" + TxtAccyear.Text;
                    GridJobCardSA[Row1 - 1, 19] = DTLevel1.Rows[i]["MaterialType"].ToString();


                    GridJobCardSA.Rows.Add();

                    DTLevel2 = BL.JobCardSelect("FillSubAssembly", DTLevel1.Rows[i]["ItemCode"].ToString(), TxtLocationCode.Text,"","",CmbSPrdType.Text);
                   
                    if (DTLevel2.Rows.Count > 0)
                    {
                        for (int j = 0; j < DTLevel2.Rows.Count; j++)
                        {                            
                            int Row2 = GridJobCardSA.Rows.Count;
                            GridJobCardSA[Row2-1,1] = TxtJobno.Text + "-" + Convert.ToString(Row2-1) + "/" + TxtAccyear.Text;
                            GridJobCardSA[Row2-1, 2] ="  "+DTLevel2.Rows[j]["ItemCode"].ToString();
                            GridJobCardSA[Row2-1, 3] = DTLevel2.Rows[j]["ItemName"].ToString();
                            GridJobCardSA[Row2 - 1, 4] = DTLevel2.Rows[j]["CustomerPartNo"].ToString();
                            GridJobCardSA[Row2-1, 5] = DTLevel2.Rows[j]["UOM"].ToString();
                            GridJobCardSA[Row2 - 1, 6] = DTLevel2.Rows[j]["BOMQty"].ToString();
                            GridJobCardSA[Row2-1, 7] = DTLevel2.Rows[j]["StockQty"].ToString();
                            GridJobCardSA[Row2 - 1, 8] = DTLevel1.Rows[i]["ReservedQty"].ToString();
                            GridJobCardSA[Row2-1, 11] = DTLevel2.Rows[j]["EqualItemCode"].ToString();
                            GridJobCardSA[Row2-1, 12] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DTLevel2.Rows[j]["EqualItemCode"].ToString());
                            GridJobCardSA[Row2-1, 13] = DTLevel2.Rows[j]["EqalStkQty"].ToString();
                            GridJobCardSA[Row2-1, 15] = DTLevel2.Rows[j]["BOMQty"].ToString();
                            GridJobCardSA[Row2 - 1, 16] = "2";
                            GridJobCardSA[Row2 - 1, 17] = DTLevel1.Rows[i]["ItemCode"].ToString();
                            GridJobCardSA[Row2 - 1, 18] = TxtLocationCode.Text + "" + TxtJobno.Text + "-" + Convert.ToString(Row1 - 1) + "/" + TxtAccyear.Text;
                            GridJobCardSA[Row2 - 1, 19] = DTLevel2.Rows[j]["MaterialType"].ToString();


                            CellStyle NewStyle3 = GridJobCardSA.Styles.Add("NewStyle3");
                            for (int i1 = 1; i1 < 19; i1++)
                            {
                                NewStyle3.ForeColor = System.Drawing.Color.DarkMagenta;
                                GridJobCardSA.SetCellStyle(Row2 - 1, i1, NewStyle3);
                            }
                           
                            GridJobCardSA.Rows.Add();

                            DTLevel3 = BL.JobCardSelect("FillSubAssembly", DTLevel2.Rows[j]["ItemCode"].ToString(), TxtLocationCode.Text,"","",CmbSPrdType.Text);

                            if (DTLevel3.Rows.Count > 0)
                            {
                                for (int k = 0; k < DTLevel3.Rows.Count; k++)
                                {
                                    int Row3 = GridJobCardSA.Rows.Count;
                                    GridJobCardSA[Row3 - 1, 1] = TxtJobno.Text + "-" + Convert.ToString(Row3-1) + "/" + TxtAccyear.Text;
                                    GridJobCardSA[Row3 - 1, 2] = "    " + DTLevel3.Rows[k]["ItemCode"].ToString();
                                    GridJobCardSA[Row3 - 1, 3] = DTLevel3.Rows[k]["ItemName"].ToString();
                                    GridJobCardSA[Row3 - 1, 4] = DTLevel3.Rows[k]["CustomerPartNo"].ToString();
                                    GridJobCardSA[Row3 - 1, 5] = DTLevel3.Rows[k]["UOM"].ToString();
                                    GridJobCardSA[Row3 - 1, 6] = DTLevel3.Rows[k]["BOMQty"].ToString();
                                    GridJobCardSA[Row3 - 1, 7] = DTLevel3.Rows[k]["StockQty"].ToString();
                                    GridJobCardSA[Row3 - 1, 8] = DTLevel1.Rows[i]["ReservedQty"].ToString();
                                    GridJobCardSA[Row3 - 1, 9] = DTLevel3.Rows[k]["EqualItemCode"].ToString();
                                    GridJobCardSA[Row3 - 1, 12] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DTLevel3.Rows[k]["EqualItemCode"].ToString());
                                    GridJobCardSA[Row3 - 1, 13] = DTLevel3.Rows[k]["EqalStkQty"].ToString();
                                    GridJobCardSA[Row3 - 1, 15] = DTLevel3.Rows[k]["BOMQty"].ToString();
                                    GridJobCardSA[Row3 - 1, 16] = "3";
                                    GridJobCardSA[Row3 - 1, 17] = DTLevel2.Rows[j]["ItemCode"].ToString();
                                    GridJobCardSA[Row3 - 1, 18] = TxtLocationCode.Text + "" + TxtJobno.Text + "-" + Convert.ToString(Row2 - 1) + "/" + TxtAccyear.Text;
                                    GridJobCardSA[Row3 - 1, 19] = DTLevel3.Rows[k]["MaterialType"].ToString();

                                    CellStyle NewStyle4 = GridJobCardSA.Styles.Add("NewStyle4");
                                    for (int i2 = 1; i2 < 19; i2++)
                                    {
                                        NewStyle4.ForeColor = System.Drawing.Color.DarkGreen;
                                        GridJobCardSA.SetCellStyle(Row3 - 1, i2, NewStyle4);
                                    }

                                    GridJobCardSA.Rows.Add();

                                    DTLevel4 = BL.JobCardSelect("FillSubAssembly", DTLevel3.Rows[k]["ItemCode"].ToString(), TxtLocationCode.Text,"","",CmbSPrdType.Text);
                                    if (DTLevel4.Rows.Count > 0)
                                    {
                                        for (int l = 0; l < DTLevel4.Rows.Count; l++)
                                        {

                                            int Row4 = GridJobCardSA.Rows.Count;
                                            GridJobCardSA[Row4 - 1, 1] = TxtJobno.Text + "-" + Convert.ToString(Row4 - 1) + "/" + TxtAccyear.Text;
                                            GridJobCardSA[Row4 - 1, 2] = "      " + DTLevel4.Rows[l]["ItemCode"].ToString();
                                            GridJobCardSA[Row4 - 1, 3] = DTLevel4.Rows[l]["ItemName"].ToString();
                                            GridJobCardSA[Row4 - 1, 4] = DTLevel4.Rows[l]["CustomerPartNo"].ToString();
                                            GridJobCardSA[Row4 - 1, 5] = DTLevel4.Rows[l]["UOM"].ToString();
                                            GridJobCardSA[Row4 - 1, 6] = DTLevel4.Rows[l]["BOMQty"].ToString();
                                            GridJobCardSA[Row4 - 1, 7] = DTLevel4.Rows[l]["StockQty"].ToString();
                                            GridJobCardSA[Row4 - 1, 8] = DTLevel1.Rows[i]["ReservedQty"].ToString();
                                            GridJobCardSA[Row4 - 1, 11] = DTLevel4.Rows[l]["EqualItemCode"].ToString();
                                            GridJobCardSA[Row4 - 1, 12] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DTLevel4.Rows[l]["EqualItemCode"].ToString());
                                            GridJobCardSA[Row4 - 1, 13] = DTLevel4.Rows[l]["EqalStkQty"].ToString();
                                            GridJobCardSA[Row4 - 1, 15] = DTLevel4.Rows[l]["BOMQty"].ToString();
                                            GridJobCardSA[Row4 - 1, 16] = "4";
                                            GridJobCardSA[Row4 - 1, 17] = DTLevel3.Rows[k]["ItemCode"].ToString();
                                            GridJobCardSA[Row4 - 1, 18] = TxtLocationCode.Text + "" + TxtJobno.Text + "-" + Convert.ToString(Row3 - 1) + "/" + TxtAccyear.Text;
                                            GridJobCardSA[Row4 - 1, 19] = DTLevel4.Rows[l]["MaterialType"].ToString();


                                            CellStyle NewStyle5 = GridJobCardSA.Styles.Add("NewStyle5");
                                            for (int i5 = 1; i5 < 19; i5++)
                                            {
                                                NewStyle5.ForeColor = System.Drawing.Color.DarkOliveGreen;
                                                GridJobCardSA.SetCellStyle(Row4 - 1, i5, NewStyle5);
                                            }

                                            
                                            GridJobCardSA.Rows.Add();


                                            DTLevel5 = BL.JobCardSelect("FillSubAssembly", DTLevel4.Rows[l]["ItemCode"].ToString(), TxtLocationCode.Text,"","",CmbSPrdType.Text);
                                            if (DTLevel5.Rows.Count > 0)
                                            {
                                                for (int m = 0; m < DTLevel5.Rows.Count; l++)
                                                {

                                                    int Row5 = GridJobCardSA.Rows.Count;
                                                    GridJobCardSA[Row5 - 1, 1] = TxtJobno.Text + "-" + Convert.ToString(Row5 - 1) + "/" + TxtAccyear.Text;
                                                    GridJobCardSA[Row5 - 1, 2] = "      " + DTLevel5.Rows[m]["ItemCode"].ToString();
                                                    GridJobCardSA[Row5 - 1, 3] = DTLevel5.Rows[m]["ItemName"].ToString();
                                                    GridJobCardSA[Row5 - 1, 4] = DTLevel5.Rows[m]["CustomerPartNo"].ToString();
                                                    GridJobCardSA[Row5 - 1, 5] = DTLevel5.Rows[m]["UOM"].ToString();
                                                    GridJobCardSA[Row5 - 1, 6] = DTLevel5.Rows[m]["BOMQty"].ToString();
                                                    GridJobCardSA[Row5 - 1, 7] = DTLevel5.Rows[m]["StockQty"].ToString();
                                                    GridJobCardSA[Row5 - 1, 8] = DTLevel1.Rows[i]["ReservedQty"].ToString();
                                                    GridJobCardSA[Row5 - 1, 11] = DTLevel5.Rows[m]["EqualItemCode"].ToString();
                                                    GridJobCardSA[Row5 - 1, 12] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DTLevel5.Rows[m]["EqualItemCode"].ToString());
                                                    GridJobCardSA[Row5 - 1, 13] = DTLevel5.Rows[m]["EqalStkQty"].ToString();
                                                    GridJobCardSA[Row5 - 1, 15] = DTLevel5.Rows[m]["BOMQty"].ToString();
                                                    GridJobCardSA[Row5 - 1, 16] = "5";
                                                    GridJobCardSA[Row5 - 1, 17] = DTLevel4.Rows[l]["ItemCode"].ToString();
                                                    GridJobCardSA[Row5 - 1, 18] = TxtLocationCode.Text + "" + TxtJobno.Text + "-" + Convert.ToString(Row4 - 1) + "/" + TxtAccyear.Text;
                                                    GridJobCardSA[Row5 - 1, 19] = DTLevel4.Rows[l]["MaterialType"].ToString();
                                                    CellStyle NewStyle6 = GridJobCardSA.Styles.Add("NewStyle6");
                                                    for (int i6 = 1; i6 < 19; i6++)
                                                    {
                                                        NewStyle6.ForeColor = System.Drawing.Color.DarkOrange;
                                                        GridJobCardSA.SetCellStyle(Row5 - 1, i6, NewStyle6);
                                                    }
                                                    
                                                    GridJobCardSA.Rows.Add();

                                                }
                                            }
                                        }
                                    }

                                }
                            }

                            SW.SWRowHeaderNocomp(GridJobCardSA);
                        }
                    }

                    GridJobCardSA.AutoSizeCols();
                    GridJobCardSA.Cols[0].Width =30;
                    GridJobCardSA.Rows[0].Height = 35;

                    GridJobCardSA.Cols[15].Visible = false;
                    GridJobCardSA.Cols[16].Visible = false;
                    GridJobCardSA.Cols[17].Visible = false;
                     
                    SW.SWRowHeaderNocomp(GridJobCardSA);
                     
                    //GridJobCardSA[Row1 - 1, 18] = SW.SWGet_Name("MaterialType","Tbl_BOMRev","PartCode", DTLevel1.Rows[i]["ItemCode"].ToString());
                }
         
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DeleteFun()
        {
            TxtJobOrderNo.Clear();
            TxtJobOrderDate.Clear();
            TxtItemCode.Clear();
            TxtItemName.Clear();
            TXtcustPartNo.Clear();
            TxtCust.Clear();
            TxtCustName.Clear();
            TxtGroupcode.Clear();
            TxtGroupname.Clear();
            TxtUom.Clear();
            TxtJobOrderQty.Clear();
            TxtJobQty.Clear();
            TxtJobOrderQty.Clear();
        }
        private void SubAssemblyFillGridSC()
        {
            try
            {
                GrdScPoDetails.Rows.Count = 1;
                GrdScPoDetails.Rows.Count = 2;
                DataTable DTLevel1 = new DataTable();
                DTLevel1 = BL.JobCardSelect("SCPoDetails",TxtItemCode.Text, TxtLocationCode.Text,txtOpCode.Text,txtScCode.Text,CmbSPrdType.Text);

                    for (int i = 0; i < DTLevel1.Rows.Count; i++)
                    {

                        int Row1 = GrdScPoDetails.Rows.Count;
                        GrdScPoDetails[Row1 - 1, 1] = DTLevel1.Rows[i]["PoNo"].ToString();
                        GrdScPoDetails[Row1 - 1, 2] = Convert.ToDateTime(SW.SWGet_Name("PoDt", "Tbl_ScPoHD", "PoNo", DTLevel1.Rows[i]["PoNo"].ToString())).ToString("dd/MM/yyyy");
                        GrdScPoDetails[Row1 - 1, 3] = DTLevel1.Rows[i]["ItemCode"].ToString();
                        GrdScPoDetails[Row1 - 1, 4] = SW.SWGet_Name("ItemName","ViwItemAllDetails","ItemCode",DTLevel1.Rows[i]["ItemCode"].ToString());
                        GrdScPoDetails[Row1 - 1, 5] = DTLevel1.Rows[i]["OperationCode"].ToString();
                        GrdScPoDetails[Row1 - 1, 6] = DTLevel1.Rows[i]["PendingQty"].ToString();
                        GrdScPoDetails[Row1 - 1, 7] = "0";
                        GrdScPoDetails[Row1 - 1, 8] = "0";
                        GrdScPoDetails.Rows.Add();
                    
                    }

                    GrdScPoDetails.AutoSizeCols();
                    GrdScPoDetails.Cols[0].Width = 30;
                    GrdScPoDetails.Rows[0].Height = 35;
                    GrdScPoDetails.Cols[5].Visible = false;
                    GrdScPoDetails.Cols[7].Visible = false;
 
                    SW.SWRowHeaderNocomp(GrdScPoDetails);
 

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
                if ((CmbProdType.Text == "Loose" || CmbProdType.Text == "Sub Assembly")&&  (CmbJobType.Text == "Labour"))
                {
                    if (TxtCustName.Text == "")
                    {
                        MessageBox.Show("Customer Should not Empty");
                        return;
                    }
                }
               
                if (BtnSubmit.Text == "&Submit")
                {
                    string SchNo = SW.SWGet_Name("JobOrderNo", "Tbl_JobOrderDt", "GrdJobOrderNo",TxtLocationCode.Text+""+TxtJobOrderNo.Text);
                    txtJCNo.Text = SW.SWGet_Name("JcNo", "Tbl_JobOrderHd", "JobOrderNo", SchNo);

                    StrAction = "Save";
                    CodeGen();
                }
                else
                {
                    StrAction = "Update";
                    
                    if (MdlAuto.StrUpate == "0")
                    {
                        MessageBox.Show("Update Allowed", SW.strCompanyName);
                        return;
                    }


                     StrAction = "Update";

                     if (chkJobCardClose.Checked == false)
                     {
                         if (SW.ChkReverseData("This Jobcard No", "Tbl_JobInitiationHd", "JobCardNo", Convert.ToString(TxtLocationCode.Text + TxtJobno.Text + "/" + TxtAccyear.Text), "", "", "Job Initiation Note"))
                         {
                             StrAction = "Update";
                         }
                         else
                         {
                             return;
                         }
                     }

                }
                if (TxtJobno.Text == "" && CmbJobCardType.Text != "Open Jobcard" && CmbProdType.Text == "FG")
                {
                    MessageBox.Show("Jobcard No should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtJobno.Focus();
                }
                DataTable Dtbom = new DataTable();
                Dtbom = BL.BOMApprovalSelect("Bomtest", TxtItemCode.Text, 0);
                if (Convert.ToInt16(Dtbom.Rows[0][0]) <= 0)
                {
                    MessageBox.Show("Please Enter The BOM ", SW.strCompanyName);
                    return;
                    DeleteFun();
                }

                DataTable DT = new DataTable();
                DT = BL.BOMApprovalSelect("BomRevision", TxtItemCode.Text, 0);
                if (DT.Rows.Count > 0)
                {
                    MessageBox.Show("This Item Bom Approval Pending ,Bom Revision No : '" + DT.Rows[0]["Reason"].ToString() + "' ", SW.strCompanyName);
                    return;
                }

                if (CmbJobCardType.Text == "Production Request" && cboLocationType.Text == "Inhouse")
                {
                    MessageBox.Show(" Please Change the Location Type Subcontractor", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    cboLocationType.Focus();
                    return;
                }
                else
                {
                    if (SW.ValidateForm(this))
                    {
                        if (TxtJobOrderNo.Text == "" && CmbProdType.Text == "FG" && CmbJobCardType.Text != "Open Jobcard")
                        {
                            MessageBox.Show("JobOrder No should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                            TxtJobOrderNo.Focus();
                            return;
                        }

                        if (ChkFinalQty() == false && cboLocationType.Text == "Inhouse")
                        {
                            return;
                        }


                        if (cboLocationType.Text == "Subcontractor")
                        {
                            //if (ChkFinalPoQty() == false)
                            //{
                            //    return;
                            //}
                        }

                        ////if (SW.ChkReverseDataQtyOnly("", "ViwJobInitiationPnd", "ItemCode", Convert.ToString(TxtItemCode.Text), "", "", "") == false)
                        ////{
                        ////    MessageBox.Show("This Item already Pending in Job Initiation Note");
                        ////    return;
                        ////}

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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Production", "Job Card");
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    GrdSubAssemply.Rows.Clear();
                    GrdScPoDetails.Rows.Count = 1;
                    StrAction = "Save";
                    TxtLocationCode.Focus();
                    GridHeading();
                    ChkSemiFinished.Checked = false;
                    TxtFrom.Text = "01/04/" + SW.AccountYear().Substring(0, 4);
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    chkJobCardClose.Visible = false;
                    chkJobCardClose.Checked = false;
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CmbJobCardType.Text = "Regular Jobcard";
                    CodeGen();
                   // FillGrid();
                    CmbJobType.Visible = true;
                   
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

        private void TbJobCard_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbJobCard.SelectedTab.Text == "Edit")
                {
                    /*SW.SWCntrlsClear(this);
                    GrdSubAssemply.Rows.Clear();
                    GridHeading();
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                     */
                    TxtFrom.Text = "01/04/" + SW.AccountYear().Substring(0, 4);
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    CmbSPrdType.Text = "FG";
                    FillGrid();
                }
                if (StrAction == "Cancel")
                {
                    SW.SWCntrlsClear(this);
                    GrdSubAssemply.Rows.Clear();
                    GridHeading();
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    TxtLocationCode.Focus();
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobCard");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobCard");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobCard");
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
            }
        }

        private void TxtJobOrderNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "" && (CmbProdType.Text == "FG" || CmbProdType.Text == "Sub Assembly"))
                {
                    Callsearch("JobOrder");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobCard");
                    FrmV.Show(this);
                }
                if (TxtLocationCode.Text != "" && CmbProdType.Text == "NPD")
                {
                    Callsearch("JobOrder");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobCard");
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
                    if (CmbProdType.Text == "FG" || CmbProdType.Text == "Sub Assembly")
                    {
                        SW.VisibleF1Hlp(lbls3, LblHlp, 0);
                    }
                    if (CmbProdType.Text == "NPD")
                    {
                        SW.VisibleF1Hlp(lbls3, LblHlp, 0);
                    }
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
                if (TxtLocationCode.Text != "" && (CmbProdType.Text == "FG" || CmbProdType.Text == "Sub Assembly"))
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("JobOrder");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobCard");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }

                if (TxtLocationCode.Text != "" && CmbProdType.Text == "NPD")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("JobOrder");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobCard");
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
                if (TxtLocationCode.Text != "" && (CmbProdType.Text == "FG" || CmbProdType.Text == "Sub Assembly"))
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("JobOrder");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobCard");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
                if (TxtLocationCode.Text != "" && CmbProdType.Text == "NPD")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("JobOrder");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobCard");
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
                if (CmbProdType.Text == "FG" || CmbProdType.Text == "Sub Assembly")
                {
                    LblHlp.Visible = false;
                    CodeGen();
                }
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
                if (CmbProdType.Text !="")
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobCard");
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
                if (TxtJobOrderNo.Text != "")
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
                if(CmbProdType.Text!="")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobCard");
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
                if (CmbProdType.Text !="")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobCard");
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
            TxtBuffQty.Text = "0";
          //  TxtJobOrderQty.Text = "0";
            TxtBalJOQty.Text = "0";
            TxtUom.Clear();
            TxtJobQty.Text = "0";
            TxtTotQty.Text = "0";
            GrdSubAssemply.Rows.Clear();
        }

        private void TxtBuffQty_Enter(object sender, EventArgs e)
        {
            try
            {
                if (TxtBuffQty.Text == "")
                {
                    TxtBuffQty.Text = "0";
                }
                if (TxtJobQty.Text == "")
                {
                    TxtJobQty.Text = "0";
                }

                TxtBuffQty.SelectAll();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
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
            TxtJobOrderNo.Clear();
            TxtJobOrderDate.Clear();
            TxtJobno.Clear();
            TxtAccyear.Clear();
            TxtJobdate.Clear();
            TxtItemCode.Clear();
            TxtItemName.Clear();
            TxtGroupcode.Clear();
            TxtGroupname.Clear();
            TxtBuffQty.Text = "0";
          //  TxtJobOrderQty.Text = "0";
            TxtBalJOQty.Text = "0";
            TxtUom.Clear();
            TxtJobQty.Text = "0";
            TxtTotQty.Text = "0";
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
                        GrdSubAssemply.Rows[i].Cells[0].Value = TxtJobno.Text + "-" + Convert.ToString(i + 1) + "/" + TxtAccyear.Text;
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
            TxtBuffQty.Text = "0";
          //  TxtJobOrderQty.Text = "0";
            TxtBalJOQty.Text = "0";
            TxtUom.Clear();
            TxtJobQty.Text = "0";
            TxtTotQty.Text = "0";
        }


        private void GrdSubAssemply_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWGridLastColRowGen(GrdSubAssemply, 0, 13);
            }
            if ((int)e.KeyCode == keyCode)
            {
                e.SuppressKeyPress = false;
            }
            else if (e.KeyCode == Keys.F2)
            {
                SW.STRowDelete(GrdSubAssemply);
            }
            else if (e.KeyCode == Keys.F3)
            {
                DataGridViewRow DataGrid = new DataGridViewRow();
                GrdSubAssemply.Rows.Insert(GrdSubAssemply.CurrentRow.Index, DataGrid);
            }
            SW.SWRowHeaderNo(GrdSubAssemply);
        }

        private void GrdSubAssemply_CellValidated(object sender, DataGridViewCellEventArgs e)
        {
          //  Double BomGrdQty;
            DataTable DTSubAssembly = new DataTable();

            if (!string.IsNullOrEmpty(Convert.ToString(TxtJobQty.Text)))
            {
                

                if (ChkQty() == false)
                {
                    return;
                }
            }

                  
        }

        private bool ChkQty()
        {
            bool ChkQty = true;

            for (int i = 1; i < GridJobCardSA.Rows.Count - 1; i++)
            {


                if (string.IsNullOrEmpty(Convert.ToString(GridJobCardSA[i, 6]))) GridJobCardSA[i, 6] = "0.0";
                if (string.IsNullOrEmpty(Convert.ToString(GridJobCardSA[i, 7]))) GridJobCardSA[i, 7] = "0.0";
                if (string.IsNullOrEmpty(Convert.ToString(GridJobCardSA[i, 8]))) GridJobCardSA[i, 8] = "0.0";
                if (string.IsNullOrEmpty(Convert.ToString(GridJobCardSA[i, 9]))) GridJobCardSA[i, 9] = "0.0";
                if (string.IsNullOrEmpty(Convert.ToString(GridJobCardSA[i, 10]))) GridJobCardSA[i, 10] = "0.0";
                if (string.IsNullOrEmpty(Convert.ToString(GridJobCardSA[i, 13]))) GridJobCardSA[i, 13] = "0.0";
                if (string.IsNullOrEmpty(Convert.ToString(GridJobCardSA[i, 14]))) GridJobCardSA[i, 14] = "0.0";



                //if (Convert.ToDouble(GridJobCardSA[i, 8]) > Convert.ToDouble(GridJobCardSA[i, 7]))
                //{
                //    MessageBox.Show("SA Quantity Should not Greater then Stock Quantity", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                //    // GridJobCardSA[i,7] = "0";
                //    // GridJobCardSA.Focus();
                //    // ChkQty = false;
                //    // goto Final;
                //}

                if (Convert.ToDouble(GridJobCardSA[i, 6]) < (Convert.ToDouble(GridJobCardSA[i, 9]) + Convert.ToDouble(GridJobCardSA[i, 10])))
                {
                    MessageBox.Show("JobCard Quantity Should not Greater then BOM Quantity", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    GridJobCardSA[i, 10] = "0";
                    GridJobCardSA[i, 9] = "0";
                    GridJobCardSA.Focus();
                    ChkQty = false;
                    goto Final;
                }


                if (Convert.ToDouble(GridJobCardSA[i, 14]) > Convert.ToDouble(GridJobCardSA[i, 13]))
                {
                    MessageBox.Show("EqualItem Issue Quantity Should not Greater then EqualItem Stock Quantity", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    //GridJobCardSA[i,12] = "0";
                    //GridJobCardSA.Focus();
                    //ChkQty = false;
                    //goto Final;

                }
            }

        Final:
            return ChkQty;
        }

        private void TxtJobQty_Enter(object sender, EventArgs e)
        {
            TxtJobQty.SelectAll();
        }


        private bool ChkPOQty()
        {
            bool ChkPOQty = true;
            double OldQty = 0;
            DataTable DTPO = new DataTable();
            int OpenPo = 0, Schedule = 0;
            double Total = 0.00;
            for (int i = 1; i < GrdScPoDetails.Rows.Count - 1; i++)
            {
                if (string.IsNullOrEmpty(Convert.ToString(GrdScPoDetails[i, 6]))) GrdScPoDetails[i, 6] = "0.0";
                if (string.IsNullOrEmpty(Convert.ToString(GrdScPoDetails[i, 8]))) GrdScPoDetails[i, 8] = "0.0";
                OpenPo = Convert.ToInt16(SW.SWGet_Name("OpenOrder", "Tbl_SCPOHd", "PoNo", Convert.ToString(GrdScPoDetails[i, 1])));
                Schedule = Convert.ToInt16(SW.SWGet_Name("Schedule", "Tbl_SCPOHd", "PoNo", Convert.ToString(GrdScPoDetails[i, 1])));
                if (OpenPo == 1 && Schedule == 0)
                {
                    Total += Convert.ToDouble(GrdScPoDetails[i, 8]);
                    TxtJobOrderQty.Text = Total.ToString();
                    TxtJobQty.Text = Total.ToString();
                }
                else
                {
                    OldQty = 0;
                    if (StrAction == "Update")
                    {
                        DTPO = BL.JobCardSelect("SelectOldPo", TxtLocationCode.Text + "" + TxtJobno.Text, Convert.ToString(GrdScPoDetails[i, 2]), "", "",CmbSPrdType.Text);
                        if (DTPO.Rows.Count > 0)
                        {
                            OldQty = Convert.ToDouble(DTPO.Rows[0]["OldQty"]);
                        }

                    }




                    if (Convert.ToDouble(GrdScPoDetails[i, 8]) > (Convert.ToDouble(GrdScPoDetails[i, 6]) + Convert.ToDouble(OldQty)))
                    {
                        MessageBox.Show("JobCard Quantity Should not Greater then Pending Quantity", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                        GrdScPoDetails[i, 8] = "0";
                        GrdScPoDetails.Focus();
                        ChkPOQty = false;
                        goto Final;
                    }
                }
            }

        Final:
            return ChkPOQty;
        }



        private bool ChkFinalQty()
        {

            #region Old Code

            //   bool ChkFinalQty = true;
            //   for (int i = 0; i < GrdSubAssemply.Rows.Count - 1; i++)
            //   {

            //       if (Convert.ToDouble(GrdSubAssemply.Rows[i].Cells[4].Value) != (Convert.ToDouble(GrdSubAssemply.Rows[i].Cells[6].Value) + Convert.ToDouble(GrdSubAssemply.Rows[i].Cells[7].Value) + Convert.ToDouble(GrdSubAssemply.Rows[i].Cells[11].Value)))
            //       {
            //           MessageBox.Show("BOM Quantity Mismatched", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
            //           GrdSubAssemply.Rows[i].Cells[7].Value = "0";
            //           GrdSubAssemply.Rows[i].Cells[7].Selected = true;
            //           ChkFinalQty = false;
            //           goto EndSt;                
            //       }
            //   }
            //EndSt:
            //   return ChkFinalQty;

            #endregion


            double JobQty = 0;
            string  MainCode = "",ItemLevel="";
            double ParentQty = 0;


            bool ChkFinalQty = true;
            for (int i = 1; i < GridJobCardSA.Rows.Count - 1; i++)
            {
                if (!string.IsNullOrEmpty(Convert.ToString(GridJobCardSA[i, 6])))
                {
                    if (string.IsNullOrEmpty(Convert.ToString(GridJobCardSA[i, 8]))) GridJobCardSA[i, 8] = "0.0";
                    if (string.IsNullOrEmpty(Convert.ToString(GridJobCardSA[i, 9]))) GridJobCardSA[i, 9] = "0.0";
                    if (string.IsNullOrEmpty(Convert.ToString(GridJobCardSA[i, 10]))) GridJobCardSA[i, 10] = "0.0";
                    if (string.IsNullOrEmpty(Convert.ToString(GridJobCardSA[i, 14]))) GridJobCardSA[i, 14] = "0.0";

                    MainCode = Convert.ToString(GridJobCardSA[i, 17]);
                    ItemLevel = Convert.ToString(GridJobCardSA[i, 16]);

                           
                    for (int k = 1; k < GridJobCardSA.Rows.Count - 1; k++)
                    {
                        if (MainCode == Convert.ToString(GridJobCardSA[k, 2]))
                        {
                            JobQty = Convert.ToDouble(GridJobCardSA[k, 10]);
                            ParentQty = Convert.ToDouble(GridJobCardSA[k, 9]);
                            k = GridJobCardSA.Rows.Count;
                        }
                        else
                        {
                            JobQty = 0;
                        }
                    }

                    if (JobQty > 0 || ItemLevel == "1")
                    {
                        if (Convert.ToDouble(GridJobCardSA[i, 6]) != (Convert.ToDouble(GridJobCardSA[i, 9]) + Convert.ToDouble(GridJobCardSA[i, 10]) + Convert.ToDouble(GridJobCardSA[i, 14])))
                        {
                            MessageBox.Show("BOM Quantity Mismatched", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                            GridJobCardSA[i, 10] = "0";
                            ChkFinalQty = false;
                            goto EndSt;
                        }
                    }
                     


                }

            }
        EndSt:
            return ChkFinalQty;
            
        }





        private void ChkSubQty()
        {
            


            double JobQty = 0,SAQty=0,EqualIssQty=0;
            string MainCode = "", ItemLevel = "";
            double ParentQty = 0,Norms=0,ActNorms=0;


           
            for (int i = 1; i < GridJobCardSA.Rows.Count - 1; i++)
            {
                if (!string.IsNullOrEmpty(Convert.ToString(GridJobCardSA[i, 6])))
                {
                    if (string.IsNullOrEmpty(Convert.ToString(GridJobCardSA[i, 8]))) GridJobCardSA[i, 8] = "0.0";
                    if (string.IsNullOrEmpty(Convert.ToString(GridJobCardSA[i, 9]))) GridJobCardSA[i, 9] = "0.0";
                    if (string.IsNullOrEmpty(Convert.ToString(GridJobCardSA[i, 10]))) GridJobCardSA[i, 10] = "0.0";
                    if (string.IsNullOrEmpty(Convert.ToString(GridJobCardSA[i, 14]))) GridJobCardSA[i, 14] = "0.0";
                    if (string.IsNullOrEmpty(Convert.ToString(GridJobCardSA[i, 15]))) GridJobCardSA[i, 15] = "0.0";

                    MainCode = Convert.ToString(GridJobCardSA[i, 17]);
                    Norms = Convert.ToDouble(GridJobCardSA[i, 15]);
                    ItemLevel = Convert.ToString(GridJobCardSA[i, 16]);
                    SAQty = Convert.ToDouble(GridJobCardSA[i, 9]);
                    EqualIssQty = Convert.ToDouble(GridJobCardSA[i, 14]);

                    JobQty = Convert.ToDouble(GridJobCardSA[i, 10]);
                    if (Convert.ToString(GridJobCardSA[i, 2]).Length > 12)
                    {
                        for (int k = 1; k < GridJobCardSA.Rows.Count - 1; k++)
                        {
                            if (MainCode == Convert.ToString(GridJobCardSA[k, 2]).TrimStart())
                            {
                                JobQty = Convert.ToDouble(GridJobCardSA[k, 10]);
                                ParentQty = Convert.ToDouble(GridJobCardSA[k, 9]) ;
                                ActNorms = JobQty * Norms;
                                GridJobCardSA[i, 6] = ActNorms.ToString();
                                GridJobCardSA[i, 10] = ActNorms - (SAQty+EqualIssQty);

                                k = GridJobCardSA.Rows.Count;
                            }
                        }

                    }


                    if (JobQty == 0)
                    {
                        GridJobCardSA[i, 10] = "0.0";
                    }


                }


              }

           

        }



        private bool ChkFinalPoQty()
        {
  
            double JobQty = 0,OldQty=0;
            

            bool ChkFinalPoQty = true;
            for (int i = 1; i < GrdScPoDetails.Rows.Count - 1; i++)
            {
                if (!string.IsNullOrEmpty(Convert.ToString(GrdScPoDetails[i, 5])))
                {
                    if (string.IsNullOrEmpty(Convert.ToString(GrdScPoDetails[i, 8]))) GrdScPoDetails[i, 8] = "0.0";
                    
                    JobQty = JobQty + Convert.ToDouble(GrdScPoDetails[i, 8]);
                }

            }

            if ( (JobQty-Convert.ToDouble(TxtJobQty.Text))!=0)
            {
                    MessageBox.Show("JobCard Quantity  and PO Qty Mismatched", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    ChkFinalPoQty = false;
            }         
                
            
            return ChkFinalPoQty;

        }



        private void GrdSubAssemply_Validated(object sender, EventArgs e)
        {
            //if (ChkFinalQty() == false)
            //{
            //    return;
            //}
        }

        private void GrdSubAssemply_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }


        private void GridHeading()
        {


            GridJobCardSA.Rows.Count = 1;
            GridJobCardSA.Cols.Count = 20;
            GridJobCardSA.Clear(C1.Win.C1FlexGrid.ClearFlags.Content, 1, 1, GridJobCardSA.Rows.Count, GridJobCardSA.Cols.Count);
            GridJobCardSA.Rows.Count = 2;




            GridJobCardSA[0, 1] = "JobCard No";
            GridJobCardSA[0, 2] = "Item Code";
            GridJobCardSA[0, 3] = "Item Name";
            GridJobCardSA[0, 4] = "Customer PartNo";
            GridJobCardSA[0, 5] = "Uom";
            GridJobCardSA[0, 6] = "BOM Qty";
            GridJobCardSA[0, 7] = "Stock Qty";
            GridJobCardSA[0, 8] = "Reserved Qty";
            GridJobCardSA[0, 9] = "SubAss Qty";
            GridJobCardSA[0, 10] = "JobCard Qty";
            GridJobCardSA[0, 11] = "Equal ItemCode";
            GridJobCardSA[0, 12] = "Equal ItemName";
            GridJobCardSA[0, 13] = "Equal ItemStock";
            GridJobCardSA[0, 14] = "Issue Qty";
            GridJobCardSA[0, 15] = "Norms";
            GridJobCardSA[0, 16] = "ItemLevel";
            GridJobCardSA[0, 17] = "ParentCode";
            GridJobCardSA[0, 18] = "ParentJobcard";
            GridJobCardSA[0, 19] = "Material Type";


            GridJobCardSA.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GridJobCardSA.Cols[0].Width=30;
            GridJobCardSA.Rows[0].Height =35;

            //Column numericCol = GridJobCardSA.Cols[8];
            //numericCol.Caption = "Numeric";
            //numericCol.DataType = typeof(double);
            //numericCol.Format = "N2";

            GridJobCardSA.Cols[11].Visible = false;
            GridJobCardSA.Cols[12].Visible = false;
            GridJobCardSA.Cols[13].Visible = false;
            GridJobCardSA.Cols[14].Visible = false;
            GridJobCardSA.Cols[15].Visible = false;
            GridJobCardSA.Cols[16].Visible = false;
            GridJobCardSA.Cols[17].Visible = false;
            GridJobCardSA.Cols[18].Visible = false;

            


            CellStyle  NewStyle = GridJobCardSA.Styles.Add("NewStyle");
            for (int i = 1; i < 11; i++)
            {
                NewStyle.BackColor = System.Drawing.Color.LightBlue;
                GridJobCardSA.SetCellStyle(0, i, NewStyle);
            }

            CellStyle NewStyle2 = GridJobCardSA.Styles.Add("NewStyle2");
   
            for (int i = 11; i < 16; i++)
            {
                NewStyle2.BackColor = System.Drawing.Color.DeepSkyBlue;
                GridJobCardSA.SetCellStyle(0, i, NewStyle2);
            }
            

        }


        private void GridHeadingScPoDetails()
        {


            GrdScPoDetails.Rows.Count = 1;
            GrdScPoDetails.Cols.Count = 9;
            GrdScPoDetails.Clear(C1.Win.C1FlexGrid.ClearFlags.Content, 1, 1, GrdScPoDetails.Rows.Count, GrdScPoDetails.Cols.Count);
            GrdScPoDetails.Rows.Count = 2;

            GrdScPoDetails[0, 1] = "Po No";
            GrdScPoDetails[0, 2] = "Po Date";
            GrdScPoDetails[0, 3] = "Item Code";
            GrdScPoDetails[0, 4] = "Item Name";
            GrdScPoDetails[0, 5] = "Operation Code";
            GrdScPoDetails[0, 6] = "Pending Qty";
            GrdScPoDetails[0, 7] = "Bom Qty";
            GrdScPoDetails[0, 8] = "JobCard Qty";
            

            GrdScPoDetails.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdScPoDetails.Cols[0].Width = 30;
            GrdScPoDetails.Rows[0].Height = 35;
 

            CellStyle NewStyle = GrdScPoDetails.Styles.Add("NewStyle");
            for (int i = 1; i < 9; i++)
            {
                NewStyle.BackColor = System.Drawing.Color.LightBlue;
                GrdScPoDetails.SetCellStyle(0, i, NewStyle);
            }

            GrdScPoDetails.Cols[5].Visible = false;
            GrdScPoDetails.Cols[7].Visible = false;
        }

        private void GridJobCardSA_Validated(object sender, EventArgs e)
        {
            if (!string.IsNullOrEmpty(Convert.ToString(TxtJobQty.Text)))
            {


                if (ChkQty() == false)
                {
                    return;
                }
                //if (chkstockQty() == false)
                //{
                //    return;

                //}
                //if (ChkFinalQty() == false)
                //{
                //return;
                //}

            }

        }

        private void GridJobCardSA_AfterEdit(object sender, RowColEventArgs e)
        {
            if (!string.IsNullOrEmpty(Convert.ToString(TxtJobQty.Text)))
            {
                ChkSubQty();
                
                if (ChkQty() == false)
                {
                    return;
                }
      
            }
        }

        private void CmbProdType_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void GridJobCardSA_KeyDown(object sender, KeyEventArgs e)
        {


        }

        private void TxtJobOrderQty_Enter(object sender, EventArgs e)
        {
            if ((CmbProdType.Text != "FG" || CmbProdType.Text == "Sub Assembly") && BtnSubmit.Text == "&Submit" && Flag == "1")
            {
                TxtJobOrderQty.Text = "";
                Flag = "0";
            }
        }

        private void CmbProdType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit" && TxtLocationCode.Text != "")
            {
                string LocCode, LocName,Prodtype;
                LocCode = TxtLocationCode.Text;
                LocName = TxtLocationName.Text;
                if ((CmbProdType.Text == "Sub Assembly" || CmbProdType.Text == "NPD")&&(CmbJobCardType.Text != "Open Jobcard"))
                {
                    CmbJobType.Text = "Manufacturing";
                    CmbJobType.Visible = true;
                     Prodtype="NPD";
                     if (CmbProdType.Text == "Sub Assembly")
                         Prodtype = "Sub";

                    if (cboLocationType.Text != "" && (CmbProdType.Text == "Sub Assembly" || CmbProdType.Text == "NPD"))
                    {
                        _intIncNo = SW.SWGetMaxCodeThree("Tbl_JobCard", "IncNo", "LocationCode", TxtLocationCode.Text, "AccYear", SWOT_MFG.MdlAuto.StrAccYear, "ProductType", CmbProdType.Text);
                        TxtJobno.Text = Prodtype.ToString() + Convert.ToString(string.Format("{0:D5}", _intIncNo));
                        TxtJobdate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                        TxtAccyear.Text = Convert.ToString(SW.STGenAccYear().ToString());

                        if (SW.SWValidateDate(Convert.ToDateTime(TxtJobdate.Text).ToString("MM/dd/yyyy")) == false)
                        {
                            TxtJobdate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                        }

                    }

                }
                else
                {
                   
                    CmbJobType.Visible = true;
                }
                TxtItemCode.Text = "";
                TxtItemName.Text = "";
                TXtcustPartNo.Text = "";
                TxtJobOrderNo.Text = "";
                TxtJobOrderQty.Text = "0.0";
                TxtGroupcode.Text = "";
                TxtGroupname.Text = "";
                TxtCust.Text = "";

                GrdSubAssemply.Rows.Clear();
                TxtLocationCode.Text = LocCode.ToString();
                TxtLocationName.Text = LocName.ToString();
                GridHeading();
                if (CmbJobCardType.Text == "Open Jobcard") CodeGen();
             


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
            try
            {
                DataTable DT = new DataTable();
                if (TxtFrom.Text != "")
                {
                    if (TxtTo.Text != "")
                    {
                        if (TxtFrom.Text.Length == 10)
                        {
                            if (TxtSJobcard.Text == "")
                            {
                                DT = BL.JobCardSelect("FromDt1","", MdlAuto.StrAccYear,TxtFrom.Text, TxtTo.Text,CmbSPrdType.Text);
                            }
                            else if (TxtSJobcard.Text != "")
                            {
                                DT = BL.JobCardSelect("FromDt2", TxtSJobcard.Text, MdlAuto.StrAccYear, TxtFrom.Text, TxtTo.Text,CmbSPrdType.Text);
                            }
                            //GrdType.Rows.Clear();
                            if (DT.Rows.Count > 0)
                            {
                                GrdType.DataSource = DT;
                                SW.SWRowHeaderNo(GrdType);
                              /*  for (int i = 0; i < DT.Rows.Count; i++)
                                {
                                    GrdType.Rows.Add();
                                    GrdType.Rows[i].Cells[0].Value = DT.Rows[i]["JobCardNo"].ToString();
                                    GrdType.Rows[i].Cells[1].Value = Convert.ToDateTime(DT.Rows[i]["JobCardDate"]).ToString("dd/MM/yyyy");
                                    GrdType.Rows[i].Cells[2].Value = DT.Rows[i]["JobOrderNo"].ToString();
                                    GrdType.Rows[i].Cells[3].Value = DT.Rows[i]["ItemCode"].ToString();
                                    GrdType.Rows[i].Cells[4].Value = DT.Rows[i]["ItemName"].ToString();
                                    GrdType.Rows[i].Cells[5].Value = DT.Rows[i]["LocationCode"].ToString();
                                    GrdType.Rows[i].Cells[6].Value = DT.Rows[i]["LocationName"].ToString();
                                }*/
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

        private void TxtTo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                DataTable DT = new DataTable();
                if (TxtFrom.Text != "")
                {
                    if (TxtTo.Text != "")
                    {
                        if (TxtFrom.Text.Length == 10)
                        {
                            if (TxtSJobcard.Text == "")
                            {
                                DT = BL.JobCardSelect("FromDt1", "", MdlAuto.StrAccYear, TxtFrom.Text, TxtTo.Text,CmbSPrdType.Text);
                            }
                            else if (TxtSJobcard.Text != "")
                            {
                                DT = BL.JobCardSelect("FromDt2", TxtSJobcard.Text, MdlAuto.StrAccYear, TxtFrom.Text, TxtTo.Text,CmbSPrdType.Text);
                            }
                           // GrdType.Rows.Clear();
                            if (DT.Rows.Count > 0)
                            {
                                GrdType.DataSource = DT;
                                SW.SWRowHeaderNo(GrdType);
                              /*  for (int i = 0; i < DT.Rows.Count; i++)
                                {
                                    GrdType.Rows.Add();
                                    GrdType.Rows[i].Cells[0].Value = DT.Rows[i]["JobCardNo"].ToString();
                                    GrdType.Rows[i].Cells[1].Value = Convert.ToDateTime(DT.Rows[i]["JobCardDate"]).ToString("dd/MM/yyyy");
                                    GrdType.Rows[i].Cells[2].Value = DT.Rows[i]["JobOrderNo"].ToString();
                                    GrdType.Rows[i].Cells[3].Value = DT.Rows[i]["ItemCode"].ToString();
                                    GrdType.Rows[i].Cells[4].Value = DT.Rows[i]["ItemName"].ToString();
                                    GrdType.Rows[i].Cells[5].Value = DT.Rows[i]["LocationCode"].ToString();
                                    GrdType.Rows[i].Cells[6].Value = DT.Rows[i]["LocationName"].ToString();
                                }*/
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

        private void TxtSItemName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ProdItem");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobCard");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSItemName_Enter(object sender, EventArgs e)
        {

        }

        private void TxtSItemName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("ProdItem");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobCard");
                    FrmV.Show(this);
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

        private void TxtSItemName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ProdItem");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobCard");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSItemName_Leave(object sender, EventArgs e)
        {

        }

        private void TxtSItemName_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSItem.Text != "")
                {
                    //GrdType.Rows.Clear();
                    DataTable DT = new DataTable();
                    DT = BL.JobCardSelect("SelectItem", TxtSJobcard.Text, MdlAuto.StrAccYear, TxtSItem.Text, TxtTo.Text,CmbSPrdType.Text);
                    if (DT.Rows.Count > 0)
                    {
                        GrdType.DataSource = DT;
                        SW.SWRowHeaderNo(GrdType);
                       /* for (int i = 0; i < DT.Rows.Count; i++)
                        {
                            GrdType.Rows.Add();
                            GrdType.Rows[i].Cells[0].Value = DT.Rows[i]["JobCardNo"].ToString();
                            GrdType.Rows[i].Cells[1].Value = Convert.ToDateTime(DT.Rows[i]["JobCardDate"]).ToString("dd/MM/yyyy");
                            GrdType.Rows[i].Cells[2].Value = DT.Rows[i]["JobOrderNo"].ToString();
                            GrdType.Rows[i].Cells[3].Value = DT.Rows[i]["ItemCode"].ToString();
                            GrdType.Rows[i].Cells[4].Value = DT.Rows[i]["ItemName"].ToString();
                            GrdType.Rows[i].Cells[5].Value = DT.Rows[i]["LocationCode"].ToString();
                            GrdType.Rows[i].Cells[6].Value = DT.Rows[i]["LocationName"].ToString();
                        }*/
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

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            TxtFrom.Text = "01/04/" + SW.AccountYear().Substring(0, 4);
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TxtSItem.Clear();
            TxtSItemName.Clear();
            TxtSJobcard.Clear();
            FillGrid();
            //GrdType.Rows.Clear();
        }

        private void BtnRefress_Click(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit" && Convert.ToDouble(TxtJobQty.Text)>0 )
            {
                SubAssemblyStkFillGrid();
                PnlStockQty.Visible = true;
                PnlStockQty.BringToFront();
            }
        }

        private void pictureBox1_Click(object sender, EventArgs e)
        {
            PnlStockQty.Visible = false;
            PnlStockQty.SendToBack();
        }

        private void SubAssemblyStkFillGrid()
        {
            try
            {
                DataTable DtInsert = new DataTable();
                DataTable DtData = new DataTable();
                DataTable DtAllocate = new DataTable();

                string com = TxtLocationCode.Text + TxtJobno.Text + "/" + TxtAccyear.Text;

                DataRow DRow = null;
                DtData.Columns.Add(new DataColumn("JobCardNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("SubAssJobCardNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData.Columns.Add(new DataColumn("BOMQty", typeof(string)));
                DtData.Columns.Add(new DataColumn("UOM", typeof(string)));
                DtData.Columns.Add(new DataColumn("StockQty", typeof(string)));
                DtData.Columns.Add(new DataColumn("JobCardQty", typeof(string)));
                DtData.Columns.Add(new DataColumn("SINO", typeof(int)));
                DtData.Columns.Add(new DataColumn("SAQty", typeof(string)));
                DtData.Columns.Add(new DataColumn("ReservedQty", typeof(string)));
                DtData.Columns.Add(new DataColumn("EqualItemCode", typeof(string)));
                DtData.Columns.Add(new DataColumn("EqualStkQty", typeof(string)));
                DtData.Columns.Add(new DataColumn("EqualIssQty", typeof(string)));
                DtData.Columns.Add(new DataColumn("Norms", typeof(string)));
                DtData.Columns.Add(new DataColumn("ItemLevel", typeof(string)));
                DtData.Columns.Add(new DataColumn("ParentCode", typeof(string)));
                DtData.Columns.Add(new DataColumn("ParentJobcard", typeof(string)));
                 
                
                for (int i = 1; i <GridJobCardSA.Rows.Count - 1; i++)
                {
                    DRow = DtData.NewRow();
                    
                    //DRow["JobCardNo"] = Convert.ToString(com);
                    //DRow["SubAssJobCardNo"] = TxtLocationCode.Text + Convert.ToString(GrdSubAssemply.Rows[i].Cells[0].Value);
                    //DRow["ItemCode"] = Convert.ToString(GrdSubAssemply.Rows[i].Cells[1].Value);
                    //DRow["BOMQty"] = Convert.ToString(GrdSubAssemply.Rows[i].Cells[4].Value);
                    //DRow["UOM"] = Convert.ToString(GrdSubAssemply.Rows[i].Cells[3].Value);
                    //DRow["StockQty"] = Convert.ToString(GrdSubAssemply.Rows[i].Cells[5].Value);
                    //DRow["SAQty"] = Convert.ToString(GrdSubAssemply.Rows[i].Cells[6].Value);
                    //DRow["JobCardQty"] = Convert.ToString(GrdSubAssemply.Rows[i].Cells[7].Value);
                    //DRow["EqualItemCode"] = Convert.ToString(GrdSubAssemply.Rows[i].Cells[8].Value);
                    //DRow["EqualStkQty"] = Convert.ToString(GrdSubAssemply.Rows[i].Cells[10].Value);
                    //DRow["EqualIssQty"] = Convert.ToString(GrdSubAssemply.Rows[i].Cells[11].Value);
          
                    DRow["JobCardNo"] = Convert.ToString(com);
                    DRow["SubAssJobCardNo"] = TxtLocationCode.Text + Convert.ToString(GridJobCardSA[i,1]);
                    DRow["ItemCode"] = Convert.ToString(GridJobCardSA[i, 2]).TrimStart();
                    DRow["BOMQty"] = Convert.ToString(GridJobCardSA[i, 6]);
                    DRow["UOM"] = Convert.ToString(GridJobCardSA[i, 5]);
                    DRow["StockQty"] = Convert.ToString(GridJobCardSA[i, 7]);
                    DRow["ReservedQty"] = Convert.ToString(GridJobCardSA[i, 8]);
                    DRow["SAQty"] = Convert.ToString(GridJobCardSA[i, 9]);
                    DRow["JobCardQty"] = Convert.ToString(GridJobCardSA[i, 10]);
                    DRow["EqualItemCode"] = Convert.ToString(GridJobCardSA[i, 11]);
                    DRow["EqualStkQty"] = Convert.ToString(GridJobCardSA[i, 13]);
                    DRow["EqualIssQty"] = Convert.ToString(GridJobCardSA[i, 14]);
                    DRow["Norms"] = Convert.ToString(GridJobCardSA[i, 15]);
                    DRow["ItemLevel"] = Convert.ToString(GridJobCardSA[i, 16]);
                    DRow["ParentCode"] = Convert.ToString(GridJobCardSA[i, 17]);
                    DRow["ParentJobcard"] = Convert.ToString(GridJobCardSA[i, 18]); 
                   
                    DRow["SINO"] = Convert.ToInt32(i + 1);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;

                }

                //if (StrAction == "Save")
                //{
                //    CodeGen();
                //}

                string SFToComponent = "";
                if (ChkSemiFinished.Checked == true)
                {
                    SFToComponent = "1";
                }
                else
                {
                    SFToComponent = "0";
                }
                DataTable DTMainAssembly = new DataTable();

                string sp = TxtJobno.Text;
                string[] sps;
                sps = sp.Split("/".ToCharArray()); 
                string Codegen = sps[1].ToString();
                string JobOrderNo = TxtLocationCode.Text + TxtJobOrderNo.Text;
                DTMainAssembly = BL.GetJobCarddTemp(com.ToString(), TxtJobdate.Text, Codegen.ToString(), TxtAccyear.Text, JobOrderNo.ToString(), TxtJobOrderDate.Text,
                TxtItemCode.Text, TxtGroupcode.Text, TxtBuffQty.Text,TxtJobOrderQty.Text, TxtUom.Text, TxtJobQty.Text, TxtTotQty.Text,
                SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), "Insert", TxtLocationCode.Text,TxtBalJOQty.Text, DtAllocate,CmbProdType.Text,SFToComponent,txtLooseFgCode.Text,cboLocationType.Text);
       
               DataTable DTSubAssembly = new DataTable();
                
               int RowCount = 0;
               Double StkQty,SuppPnd=0,ScPnd=0,inPnd=0;
               GrdSubAssData.Rows.Count = 1;
                
                for (int i = 1; i < DTMainAssembly.Rows.Count+1; i++)
                {
                    GrdSubAssData.Rows.Add();
                    StkQty = 0;
                    RowCount = GrdSubAssData.Rows.Count;
                    GrdSubAssData[RowCount - 1, 1] = "";
                    GrdSubAssData[RowCount - 1, 2] = DTMainAssembly.Rows[i-1]["FgCode"].ToString();
                    GrdSubAssData[RowCount - 1, 3] = DTMainAssembly.Rows[i-1]["ItemCode"].ToString();
                    GrdSubAssData[RowCount - 1, 4] = DTMainAssembly.Rows[i - 1]["ItemName"].ToString();
                    GrdSubAssData[RowCount - 1, 5] = DTMainAssembly.Rows[i-1]["Qty"].ToString();
                    GrdSubAssData[RowCount - 1, 11] = DTMainAssembly.Rows[i - 1]["uom"].ToString();
                    //GrdSubAssData[RowCount - 1, 6] = SW.SWGet_SumQtyTwo("Quantity", "Tbl_ItemStock", "ItemCode", DTMainAssembly.Rows[i-1]["ItemCode"].ToString(), "LocationCode", TxtLocationCode.Text);

                    DataTable DtStk = new DataTable();
                    StkQty = 0;
                    DtStk = BL.MatReqselect("MainStock", DTMainAssembly.Rows[i - 1]["ItemCode"].ToString(), TxtLocationCode.Text, "", DTMainAssembly.Rows[i - 1]["ItemCode"].ToString(), "", "","");
                    if (DtStk.Rows.Count > 0)
                    {
                        if (DtStk.Rows[0]["Qty"] == DBNull.Value)
                        {
                            StkQty = 0;
                        }
                        else
                        {
                            StkQty = Convert.ToDouble(DtStk.Rows[0]["Qty"].ToString());
                        }
                    }
                    GrdSubAssData[RowCount - 1, 6] = StkQty.ToString();
                    
                    
                    GrdSubAssData.Cols[5].Format = "N4";
                    if (Convert.ToDouble(DTMainAssembly.Rows[i-1]["Qty"]) > Convert.ToDouble(GrdSubAssData[RowCount - 1, 6]))
                    {
                        GrdSubAssData.Rows[GrdSubAssData.Rows.Count - 1].StyleNew.BackColor = Color.Red;
                    }

                    // Reserved Qty
                    StkQty = 0;
                    DtStk.Rows.Clear();
                    DtStk = BL.MatReqselect("ReserveStock", DTMainAssembly.Rows[i - 1]["ItemCode"].ToString(), TxtLocationCode.Text, "", DTMainAssembly.Rows[i - 1]["ItemCode"].ToString(), "", "", "");
                    if (DtStk.Rows.Count > 0)
                    {
                        if (DtStk.Rows[0]["Qty"] == DBNull.Value)
                        {
                            StkQty = 0;
                        }
                        else
                        {
                            StkQty = Convert.ToDouble(DtStk.Rows[0]["Qty"].ToString());
                        }
                    }
                    GrdSubAssData[RowCount - 1, 7] = StkQty.ToString();

                    SuppPnd = 0; ScPnd = 0; inPnd = 0;
                    DtStk.Rows.Clear();
                    DtStk = BL.MatReqselect("PendingStock", DTMainAssembly.Rows[i - 1]["ItemCode"].ToString(), TxtLocationCode.Text, "", DTMainAssembly.Rows[i - 1]["ItemCode"].ToString(), "", "","");
                    if (DtStk.Rows.Count > 0)
                    {
                        if (DtStk.Rows[0]["SuppPnd"] == DBNull.Value)
                        {
                            SuppPnd  = 0;
                        }
                        else
                        {
                            SuppPnd = Convert.ToDouble(DtStk.Rows[0]["SuppPnd"].ToString());
                        }

                        if (DtStk.Rows[0]["ScPnd"] == DBNull.Value)
                        {
                            ScPnd = 0;
                        }
                        else
                        {
                            ScPnd = Convert.ToDouble(DtStk.Rows[0]["ScPnd"].ToString());
                        }

                        if (DtStk.Rows[0]["InwardPnd"] == DBNull.Value)
                        {
                            inPnd = 0;
                        }
                        else
                        {
                            inPnd = Convert.ToDouble(DtStk.Rows[0]["InwardPnd"].ToString());
                        }
                    }

                    GrdSubAssData[RowCount - 1, 8] = SuppPnd.ToString();
                    GrdSubAssData[RowCount - 1, 9] = inPnd.ToString();
                    GrdSubAssData[RowCount - 1, 10] = inPnd.ToString();
                    
                     
                }
                GrdSubAssData.AutoSizeCols();
                GrdSubAssData.Cols[5].Format = "N4";
                GrdSubAssData.Cols[6].Format = "N4";
                GrdSubAssData.Cols[7].Format = "N4";
                GrdSubAssData.Cols[8].Format = "N4";
                GrdSubAssData.Cols[9].Format = "N4";
                GrdSubAssData.Cols[10].Format = "N4";
                
                SW.SWRowHeaderNoComp(GrdSubAssData);

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void cboLocationType_SelectedIndexChanged(object sender, EventArgs e)
        {

            if (CmbProdType.Text == "Loose")
            {
                CmbJobType.Text = "Manufacturing";
                CmbJobType.Visible = true;
                if (cboLocationType.Text != "" && CmbProdType.Text == "Loose")
                {
                    _intIncNo = SW.SWGetMaxCodeThree("Tbl_JobCard", "IncNo", "LocationCode", TxtLocationCode.Text, "AccYear", SWOT_MFG.MdlAuto.StrAccYear, "ProductType", CmbProdType.Text);
                    TxtJobno.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                    TxtJobdate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                    TxtAccyear.Text = Convert.ToString(SW.STGenAccYear().ToString());

                    if (SW.SWValidateDate(Convert.ToDateTime(TxtJobdate.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtJobdate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    }

                }

            }
            else
            {

                CmbJobType.Visible = true;
            }


            if (cboLocationType.Text == "Subcontractor")
            {
                CmbJobType.Text = "Manufacturing";
                CmbJobType.Visible = false;
                GBScPoDetails.Visible = true;
                GBSADetails.Visible = false;
                GridHeadingScPoDetails();
            }
            else
            {
                CmbJobType.Text = "Manufacturing";
                CmbJobType.Visible = true;
                GBScPoDetails.Visible = false;
                GBSADetails.Visible = true;
            }
        }

        private void txtScPoNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SCPO");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobCard");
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

        private void txtScPoNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("SCPO");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobCard");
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

        private void txtScPoNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    Callsearch("SCPO");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobCard");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdScPoDetails_AfterEdit(object sender, RowColEventArgs e)
        {
            if (!string.IsNullOrEmpty(Convert.ToString(TxtJobQty.Text)))
            {
                if (ChkPOQty() == false)
                {
                    return;
                }

            }

        }

        private void GrdScPoDetails_Validated(object sender, EventArgs e)
        {
            if (!string.IsNullOrEmpty(Convert.ToString(TxtJobQty.Text)))
            {
                if (ChkPOQty() == false)
                {
                    return;
                }

            }
        }

        private void TxtGroupname_TextChanged(object sender, EventArgs e)
        {

        }

        private void CmbJobType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (CmbJobType.Text == "Labour")
                {
                    TxtCustName.Visible = true;
                    lblcust.Visible = true;
                    TxtItemCode.Visible = true;
                }
                else
                {
                    TxtCustName.Visible = false ;
                    lblcust.Visible = false;
                   
                }
            }
        }

        private void CmbProdType_TextChanged(object sender, EventArgs e)
        {
            if (CmbProdType.Text == "Loose")
            {
                TxtJobOrderNo.Enabled = false;
            }
            else
            {
                TxtJobOrderNo.Enabled = true;
            }
        }

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }

        private void CmbJobCardType_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void GrdType_Sorted(object sender, EventArgs e)
        {
            SW.SWRowHeaderNo(GrdType);
        }

        private void TxtCustName_DoubleClick(object sender, EventArgs e)
        {
            if ((CmbProdType.Text == "FG" || CmbProdType.Text == "Sub Assembly") && CmbJobType.Text == "Labour")
            {
                Callsearch("Customer");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobCard");
                FrmV.Show(this);
            }
            else if ((CmbProdType.Text == "Loose" || CmbProdType.Text == "Sub Assembly")&& CmbJobType.Text == "Labour")
            {
                Callsearch("Customer");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobCard");
                FrmV.Show(this);
            }
        }

        private void TxtCustName_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((CmbProdType.Text == "FG" || CmbProdType.Text == "Sub Assembly") && CmbJobType.Text == "Labour")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Customer");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobCard");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
                else if ((CmbProdType.Text == "Loose" || CmbProdType.Text == "Sub Assembly")&& CmbJobType.Text == "Labour")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Customer");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobCard");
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

        private void TxtCustName_KeyDown_1(object sender, KeyEventArgs e)
        {
            try
            {
                if ((CmbProdType.Text == "FG" || CmbProdType.Text == "Sub Assembly") && CmbJobType.Text == "Labour")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Customer");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobCard");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                else if ((CmbProdType.Text == "Loose" || CmbProdType.Text == "Sub Assembly") && CmbJobType.Text == "Labour")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Customer");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobCard");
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

        private void Edit_Click(object sender, EventArgs e)
        {

        }

        private void CmbSPrdType_SelectedIndexChanged(object sender, EventArgs e)
        {
            
            FillGrid();
        }

        private void GrdType_CellClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void CmbJobCardType_SelectedIndexChanged(object sender, EventArgs e)
        {
            TxtJobOrderNo.Text = "";
            TxtItemCode.Text = "";

            if (CmbJobCardType.Text == "Open Jobcard")
            {
                TxtJobOrderNo.Visible = false;
                label4.Visible = false;
                lbls3.Visible = false;
            }
            else if (CmbJobCardType.Text == "Production Request")
            {
                cboLocationType.Text = "Subcontractor";
                TxtJobOrderNo.Visible = true;
                label4.Visible = true;
                lbls3.Visible = true;
            }
            else
            {
                TxtJobOrderNo.Enabled = true;
                TxtJobOrderNo.Visible = true ;
                label4.Visible = true ;
                lbls3.Visible = true;
            }
            

            CodeGen();
             
        }

        private void GridJobCardSA_LeaveCell(object sender, EventArgs e)
        {
            chkstockQty();
        }

        private bool chkstockQty()
        {
            bool chkstockQty = true;
            int Currentrow = GridJobCardSA.Row;
            if (GridJobCardSA.ColSel == 10)
            {
             
              //for (int i = 1; i < GridJobCardSA.Rows.Count - 1; i++)
                //{


                if (string.IsNullOrEmpty(Convert.ToString(GridJobCardSA[Currentrow, 6]))) GridJobCardSA[Currentrow, 6] = "0.0";
                if (string.IsNullOrEmpty(Convert.ToString(GridJobCardSA[Currentrow, 7]))) GridJobCardSA[Currentrow, 7] = "0.0";
                if (string.IsNullOrEmpty(Convert.ToString(GridJobCardSA[Currentrow, 8]))) GridJobCardSA[Currentrow, 8] = "0.0";
                if (string.IsNullOrEmpty(Convert.ToString(GridJobCardSA[Currentrow, 9]))) GridJobCardSA[Currentrow, 9] = "0.0";
                if (string.IsNullOrEmpty(Convert.ToString(GridJobCardSA[Currentrow, 10]))) GridJobCardSA[Currentrow, 10] = "0.0";
                if (string.IsNullOrEmpty(Convert.ToString(GridJobCardSA[Currentrow, 13]))) GridJobCardSA[Currentrow, 13] = "0.0";
                if (string.IsNullOrEmpty(Convert.ToString(GridJobCardSA[Currentrow, 14]))) GridJobCardSA[Currentrow, 14] = "0.0";

                Double stockqty = (Convert.ToDouble(GridJobCardSA[Currentrow, 7]));
                Double Reservedqty = (Convert.ToDouble(GridJobCardSA[Currentrow, 8]));
                double Totalstck = (stockqty - Reservedqty);


                if (Convert.ToDouble(Totalstck) < (Convert.ToDouble(GridJobCardSA[Currentrow, 9]) + Convert.ToDouble(GridJobCardSA[Currentrow, 10])))
                {
                    MessageBox.Show("Total Available Stock " + Totalstck + "   Should not Greater then SubAss Quantity", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    GridJobCardSA[Currentrow, 10] = "0";
                    GridJobCardSA[Currentrow, 9] = "0";
                    GridJobCardSA.Focus();
                    chkstockQty = false;
                    goto Final;
                }
            }
            //}
        Final:
            return chkstockQty;
        }

        private void ChkFillsubass_CheckedChanged(object sender, EventArgs e)
        {
            try
             {
                if (ChkFillsubass.Checked == true)
                {
                    if (TxtBuffQty.Text == "")
                    {
                        TxtBuffQty.Text = "0";
                    }
                    if (TxtJobQty.Text == "")
                    {
                        TxtJobQty.Text = "0";
                    }

                    Digit();


                    if (TxtBuffQty.Text != "")
                    {
                        if (TxtJobQty.Text != "")
                        {
                            DataTable DTSubAssembly = new DataTable();
                            Double total, BuffQty, BalJOQty,ReservedQty, BomGrdQty;
                            BuffQty = Convert.ToDouble(TxtBuffQty.Text) * Convert.ToDouble(TxtJobOrderQty.Text) / 100;



                            if (Convert.ToDouble(TxtJobQty.Text) > 0)
                            {
                                //BalJOQty = Convert.ToDouble(TxtJobOrderQty.Text) - Convert.ToDouble(TxtJobQty.Text);
                                //TxtBalJOQty.Text = BalJOQty.ToString();
                                //total = Convert.ToDouble(TxtJobQty.Text) + BuffQty;
                                //TxtTotQty.Text = total.ToString("F4");
                                //DTSubAssembly = BL.JobCardSelect("FillSubAssembly", TxtItemCode.Text, "", "", "", CmbSPrdType.Text);

                                for (int i = 0; i < GridJobCardSA.Rows.Count - 1; i++)
                                {

                                    //    #region OldCode

                                    //    BomGrdQty = Convert.ToDouble(TxtJobQty.Text) * Convert.ToDouble(DTSubAssembly.Rows[i]["BOMQty"].ToString());
                                    //    GrdSubAssemply.Rows[i].Cells[4].Value = BomGrdQty.ToString();
                                    //    if (GrdSubAssemply.Rows[i].Cells[4].Value != null && GrdSubAssemply.Rows[i].Cells[5].Value != null)
                                    //    {
                                    //        Double BOmQty, StkQty, JobCardQty = 0;
                                    //        BOmQty = Convert.ToDouble(GrdSubAssemply.Rows[i].Cells[4].Value);
                                    //        StkQty = Convert.ToDouble(GrdSubAssemply.Rows[i].Cells[5].Value);
                                    //        if (BOmQty >= StkQty)
                                    //        {
                                    //            JobCardQty = BOmQty - StkQty;
                                    //        }
                                    //        GrdSubAssemply.Rows[i].Cells[7].Value = Convert.ToString(JobCardQty);
                                    //    }
                                    //    #endregion

                                    //////BomGrdQty = Convert.ToDouble(TxtJobQty.Text) * Convert.ToDouble(GridJobCardSA[i + 1, 15]);

                                    ////////if (Convert.ToString(GridJobCardSA[i+1, 15]) == "1")
                                    ////////{
                                    //////GridJobCardSA[i + 1, 6] = BomGrdQty.ToString("F4");
                                    //////GridJobCardSA[i + 1, 10] = 0.00;
                                    //////if (GridJobCardSA[i + 1, 6] != null && GridJobCardSA[i + 1, 7] != null)
                                    //////{
                                    //////    Double BOmQty, StkQty, JobCardQty = 0;
                                    //////    BOmQty = Convert.ToDouble(GridJobCardSA[i + 1, 6]);
                                    //////    StkQty = Convert.ToDouble(GridJobCardSA[i + 1, 7]);
                                    //////    ReservedQty = Convert.ToDouble(GridJobCardSA[i + 1, 8]);
                                    //////    if (BOmQty >= StkQty)
                                    //////    {
                                    //////        JobCardQty = BOmQty - StkQty;
                                    //////    }

                                    //////    if (BOmQty <= (StkQty - ReservedQty))
                                    //////    {
                                    //////        GridJobCardSA[i + 1, 9] = Convert.ToString(BOmQty.ToString("F4"));
                                    //////    }
                                    //////    else
                                    //////    {
                                    //////        GridJobCardSA[i + 1, 10] = Convert.ToString(BOmQty.ToString("F4"));
                                    //////    }

                                    //////}
                                    //}




                                    ////else
                                    ////{

                                    ////    GridJobCardSA[i + 1, 6] = "0.0";
                                    ////    GridJobCardSA[i + 1, 6] = BomGrdQty.ToString("F4");
                                    ////}


                                    BomGrdQty = Convert.ToDouble(TxtJobQty.Text) * Convert.ToDouble(GridJobCardSA[i + 1, 15]);

                                    //if (Convert.ToString(GridJobCardSA[i+1, 15]) == "1")
                                    //{
                                    GridJobCardSA[i + 1, 6] = BomGrdQty.ToString("F4");
                                    GridJobCardSA[i + 1, 10] = 0.00;
                                    if (GridJobCardSA[i + 1, 6] != null && GridJobCardSA[i + 1, 7] != null)
                                    {
                                        Double BOmQty, StkQty, JobCardQty = 0;
                                        BOmQty = Convert.ToDouble(GridJobCardSA[i + 1, 6]);
                                        StkQty = Convert.ToDouble(GridJobCardSA[i + 1, 7]);
                                        ReservedQty = Convert.ToDouble(GridJobCardSA[i + 1, 8]);
                                        if (BOmQty >= StkQty)
                                        {
                                            JobCardQty = BOmQty - StkQty;
                                        }

                                        if (BOmQty <= (StkQty - ReservedQty))
                                        {
                                            GridJobCardSA[i + 1, 9] = Convert.ToString(BOmQty.ToString("F4"));
                                        }
                                        else
                                        {
                                            GridJobCardSA[i + 1, 10] = Convert.ToString(BOmQty.ToString("F4"));
                                        }

                                    }
                                    //}
                                    else
                                    {

                                        GridJobCardSA[i + 1, 6] = "0.0";
                                        GridJobCardSA[i + 1, 6] = BomGrdQty.ToString("F4");
                                    }
                                }



                                
                            }

                        }
                    }
                }
                else
                {

                    for (int i = 0; i < GridJobCardSA.Rows.Count - 1; i++)
                    {
                        GridJobCardSA[i + 1, 9] = 0.00;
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
    }
}
            
      