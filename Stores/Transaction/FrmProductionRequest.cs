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
    public partial class FrmProductionRequest : Form
    {
        String Scdc = "Subcontractor DC";
        SWOTCommon SW = new SWOTCommon();
        SWOTCommonNew SWNew = new SWOTCommonNew();

        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        int _intIncNo;
        DataRow DRow5 = null;
        DataRow DRow6 = null;
        DataTable DtData5 = new DataTable();
        DataTable DtData6 = new DataTable();
        DataTable DtAllocate5 = new DataTable();
        DataTable DtAllocate6 = new DataTable();
        DataTable DtAllocate3 = new DataTable();
        DataTable DtData1 = new DataTable();
        bool Flag = true;
        public FrmProductionRequest()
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
       
        private void FrmSubDc_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Stores", "Production Request");
            DtData5.Columns.Add(new DataColumn("ProdRequestNo", typeof(string)));
            DtData5.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DtData5.Columns.Add(new DataColumn("ReceivedQty", typeof(string)));
            DtData5.Columns.Add(new DataColumn("MaterialCode", typeof(string)));
            DtData5.Columns.Add(new DataColumn("MaterialName", typeof(string)));
            DtData5.Columns.Add(new DataColumn("UOM", typeof(string)));
            DtData5.Columns.Add(new DataColumn("Qty", typeof(string)));
            DtData5.Columns.Add(new DataColumn("Length", typeof(string)));
            DtData5.Columns.Add(new DataColumn("Width", typeof(string)));
            DtData5.Columns.Add(new DataColumn("Thickness", typeof(string)));
            DtData5.Columns.Add(new DataColumn("Weight", typeof(string)));
            DtData5.Columns.Add(new DataColumn("StockType", typeof(string)));
            DtData5.Columns.Add(new DataColumn("SlNo", typeof(int)));
            DtData5.Columns.Add(new DataColumn("RowNo", typeof(int)));

            DtData6.Columns.Add(new DataColumn("ProdRequestNo", typeof(string)));
            DtData6.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DtData6.Columns.Add(new DataColumn("ScrapItemCode", typeof(string)));
            DtData6.Columns.Add(new DataColumn("ScrapWeight", typeof(string)));
            DtData6.Columns.Add(new DataColumn("Deviation", typeof(string)));
            DtData6.Columns.Add(new DataColumn("ComponentWeight", typeof(string)));
            DtData6.Columns.Add(new DataColumn("CutBitWeight", typeof(string)));
            DtData6.Columns.Add(new DataColumn("ScrapPer", typeof(string)));
            DtData6.Columns.Add(new DataColumn("TotalWeight", typeof(string)));
            DtData6.Columns.Add(new DataColumn("PType", typeof(string)));
           // FillGrid();
            SW.SWGridColor(GridReturnItem);
            SW.SWGridColor(GridSheet);
            SW.SWGridColor(GridBomMaterial);
            SW.SWGridColor(GrdIssueItem);
            SW.SWGridColor(GrdFillGrid);
            SW.SWRowHeaderNo(GrdFillGrid);

            //EnableTab(TabcuttingPlan.TabPages[TabcuttingPlan.SelectedIndex = 1], false);
        }


        private void GridSheet_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            if (GridSheet.CurrentCell.ColumnIndex == 11)
            {
                if (Convert.ToString(GridSheet.CurrentRow.Cells[3].Value) != "")
                {
                    GrpMain.SendToBack();
                    GrpMain.Visible = false;
                    GrbShearing.Visible = true;

                    TxtShearingItemName.Text = Convert.ToString(GridSheet.Rows[GridSheet.CurrentRow.Index].Cells[1].Value);
                    TxtShearingItemCode.Text = Convert.ToString(GridSheet.Rows[GridSheet.CurrentRow.Index].Cells[0].Value);
                    TxtshearWeight.Text = Convert.ToString(GridSheet.Rows[GridSheet.CurrentRow.Index].Cells[9].Value);
                    txtLength.Text = (Convert.ToString(GridSheet.CurrentRow.Cells[6].Value));
                    TxtWidth.Text = (Convert.ToString(GridSheet.CurrentRow.Cells[7].Value));
                    TxtThickness.Text = (Convert.ToString(GridSheet.CurrentRow.Cells[8].Value));

                    TxtStandard.Text = SW.SWGet_Name("Standard", "Tbl_ItemHd", "ItemCode", TxtShearingItemCode.Text);
                    txtGrade.Text = SW.SWGet_Name("Grade", "Tbl_ItemHd", "ItemCode", TxtShearingItemCode.Text);
                    txtStdname.Text = SW.SWGet_Name("StandardName", "Tbl_StandardMaster", "StandardCode", TxtStandard.Text);
                    txtGradename.Text = SW.SWGet_Name("GradeName", "Tbl_GradeMaster", "GradeCode", txtGrade.Text);
                    //string ProcessType = Convert.ToString(GrdSCGrn.CurrentRow.Cells[0].Value);

                    //String RecQty = Convert.ToString(GridSheet.CurrentRow.Cells[9].Value);
                    //String PndQty = Convert.ToString(GridSheet.CurrentRow.Cells[7].Value);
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
                else
                {
                    MessageBox.Show("Quantity Should not Empty");
                }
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
                if (GridSheet.CurrentRow.Cells[0].Value.ToString() != string.Empty)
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
                            if ((DtData5.Rows[inti]["ProdRequestNo"].ToString() == TxtLocationCode.Text + txtPrdReqNo.Text + "/" + txtAccYear.Text.Trim()) && (DtData5.Rows[inti]["ItemCode"].ToString() == Convert.ToString(GridSheet.CurrentRow.Cells[0].Value)))
                            {
                                GrdIssueItem.Rows.Add();
                                GrdIssueItem.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["MaterialCode"].ToString();
                                GrdIssueItem.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["MaterialName"].ToString();
                                GrdIssueItem.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["UOM"].ToString();
                                GrdIssueItem.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["Qty"].ToString();
                                GrdIssueItem.Rows[intr].Cells[4].Value = DataTab.Rows[inti]["Length"].ToString();
                                GrdIssueItem.Rows[intr].Cells[5].Value = DataTab.Rows[inti]["Width"].ToString();
                                GrdIssueItem.Rows[intr].Cells[6].Value = DataTab.Rows[inti]["Thickness"].ToString();
                                GrdIssueItem.Rows[intr].Cells[7].Value = DataTab.Rows[inti]["Weight"].ToString();
                                GrdIssueItem.Rows[intr].Cells[8].Value = DataTab.Rows[inti]["StockType"].ToString();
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
                            if ((DtData6.Rows[inti]["ProdRequestNo"].ToString() == TxtLocationCode.Text + txtPrdReqNo.Text + "/" + txtAccYear.Text.Trim()) && (DtData6.Rows[inti]["ItemCode"].ToString() == Convert.ToString(GridSheet.CurrentRow.Cells[0].Value)))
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
        private void BtnShearingCancel_Click(object sender, EventArgs e)
        {
            GrbShearing.Visible = false;
            GrbShearing.SendToBack();
            GrpMain.Visible = true;
            //txtJobCardNo.Text = Convert.ToString(GrdSCGrn.Rows[GrdSCGrn.CurrentRow.Index].Cells[2].Value);
            
        }

        private void BtnCutOk_Click(object sender, EventArgs e)
        {
           

            if (SW.SWGridValidate(GrdIssueItem))
            {
                WeightTotal();
                if (Convert.ToDouble(TxtshearWeight.Text) != Convert.ToDouble(TxtTotalWeightShearing.Text))
                {
                    MessageBox.Show("Weight Mismatched", SW.strCompanyName);
                    return;
                }
                InnerDataDel5(DtData5);
                InnerDataDel6(DtData6);
                string com = TxtLocationCode.Text + txtPrdReqNo.Text + "/" + txtAccYear.Text;
                for (int i = 0; i < GrdIssueItem.Rows.Count - 1; i++)
                {
                    DRow5 = DtData5.NewRow();
                    DRow5["ProdRequestNo"] = Convert.ToString(com);
                    DRow5["ItemCode"] = GridSheet.CurrentRow.Cells[0].Value;
                    DRow5["ReceivedQty"] = GridSheet.CurrentRow.Cells[9].Value;
                    DRow5["MaterialCode"] = GrdIssueItem.Rows[i].Cells[0].Value;
                    DRow5["MaterialName"] = GrdIssueItem.Rows[i].Cells[1].Value;
                    DRow5["UOM"] = GrdIssueItem.Rows[i].Cells[2].Value;
                    DRow5["Qty"] = GrdIssueItem.Rows[i].Cells[3].Value;
                    DRow5["Length"] = GrdIssueItem.Rows[i].Cells[4].Value;
                    DRow5["Width"] = GrdIssueItem.Rows[i].Cells[5].Value;
                    DRow5["Thickness"] = GrdIssueItem.Rows[i].Cells[6].Value;
                    DRow5["Weight"] = GrdIssueItem.Rows[i].Cells[7].Value;
                    DRow5["StockType"] = GrdIssueItem.Rows[i].Cells[8].Value;
                    DRow5["RowNo"] = Convert.ToInt16(GridSheet.CurrentRow.Index + 1);
                    DRow5["SLNO"] = Convert.ToInt32(i) + 1;
                    DtData5.Rows.Add(DRow5);
                    DtAllocate5 = DtData5;
                }

                if (TxtScrapCode.Text != "")
                {
                    DRow6 = DtData6.NewRow();
                    DRow6["ProdRequestNo"] = Convert.ToString(com);
                    DRow6["ItemCode"] = GridSheet.CurrentRow.Cells[0].Value;
                    DRow6["ScrapItemCode"] = TxtScrapCode.Text;
                    DRow6["ScrapWeight"] = TxtScrapWeight.Text == "" ? "0.00" : TxtScrapWeight.Text;
                    DRow6["Deviation"] = TxtDeviation.Text == "" ? "0.00" : TxtDeviation.Text;
                    DRow6["ComponentWeight"] = TxtComPonent.Text == "" ? "0.00" : TxtComPonent.Text;
                    DRow6["CutBitWeight"] = TxtCutBit.Text == "" ? "0.00" : TxtCutBit.Text;
                    DRow6["ScrapPer"] = Txtscrapper.Text == "" ? "0.00" : Txtscrapper.Text;
                    DRow6["TotalWeight"] = TxtTotalWeightShearing.Text == "" ? "0.00" : TxtTotalWeightShearing.Text;
                    DRow6["PType"] = "Production Request";
                    DtData6.Rows.Add(DRow6);
                    DtAllocate6 = DtData6;
                }

                //MainVisibleStatus("Enable");
                //GrpBox1.Visible = true;
                //GrpBox2.Visible = true;
                //GrpBox3.Visible = true;
                //GrpBoxDc.Visible = false;
                //GrbShearing.Visible = false;
                //GrdSCGrn.Visible = true;
                //DTP1.Visible = true;
                //DTP2.Visible = true;
                //DTP3.Visible = true;
                //LblHelp1.Visible = false;
                //LblHelp2.Visible = false;
                //LblDate.Visible = false;

            }


           
            //GrbShearing.SendToBack();
          

            GrpMain.Visible = true;
            GrbShearing.Visible = false;
            TabcuttingPlan.Visible = true;

        }
        private void WeightTotal()
        {
            double Weight = 0.00, Component = 0.00, CutBit = 0.00, Scrap = 0.00;
            for (int i = 0; i < GrdIssueItem.Rows.Count - 1; i++)
            {
                Weight += Convert.ToDouble(GrdIssueItem.Rows[i].Cells[7].Value);
                if (Convert.ToString(GrdIssueItem.Rows[i].Cells[8].Value) == "Component")
                {
                    Component += Convert.ToDouble(GrdIssueItem.Rows[i].Cells[7].Value);
                }
                else if (Convert.ToString(GrdIssueItem.Rows[i].Cells[8].Value) == "Cut Bit")
                {
                    CutBit += Convert.ToDouble(GrdIssueItem.Rows[i].Cells[7].Value);
                }
                else if (Convert.ToString(GrdIssueItem.Rows[i].Cells[8].Value) == "Scrap")
                {
                    Scrap += Convert.ToDouble(GrdIssueItem.Rows[i].Cells[7].Value);
                }
            }

            if (TxtScrapWeight.Text == "")
            {
                TxtScrapWeight.Text = "0.00";
            }
            if (TxtDeviation.Text == "")
            {
                TxtDeviation.Text = "0.00";
            }

            TxtTotalWeightShearing.Text = Convert.ToDouble(Weight + Convert.ToDouble(TxtScrapWeight.Text) + Convert.ToDouble(TxtDeviation.Text)).ToString("0.00");
            TxtBalance.Text = Convert.ToDouble(Convert.ToDouble(TxtshearWeight.Text) - (Weight + Convert.ToDouble(TxtScrapWeight.Text) + Convert.ToDouble(TxtDeviation.Text))).ToString("0.00");
            TxtComPonent.Text = Component.ToString();
            TxtCutBit.Text = CutBit.ToString();
            Txtscrap.Text = Convert.ToDouble(Scrap + Convert.ToDouble(TxtScrapWeight.Text)).ToString();
            Scrap = Convert.ToDouble(Txtscrap.Text);
            if (Scrap > 0)
            {
                Txtscrapper.Text = Math.Round((Scrap / (Component + CutBit)) * 100, 2).ToString();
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

        private void InnerDataDel5(DataTable DT1)
        {
            try
            {
                String EntryNo = TxtLocationCode.Text + txtPrdReqNo.Text + "/" + txtAccYear.Text;
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        String PartCode = Convert.ToString(GridSheet.CurrentRow.Cells[0].Value);

                        if ((DtData5.Rows[j - 1][0].ToString() == EntryNo) && DtData5.Rows[j - 1][1].ToString() == PartCode)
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
                String EntryNo = TxtLocationCode.Text + txtPrdReqNo.Text + "/" + txtAccYear.Text;
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        String PartCode = Convert.ToString(GridSheet.CurrentRow.Cells[0].Value);

                        if ((DtData6.Rows[j - 1][0].ToString() == EntryNo) && DtData6.Rows[j - 1][1].ToString() == PartCode)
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
        public void Callsearch(String _strOpt)
        {
            try
            {
                switch (_strOpt)
                {

                    case "Location":
                         String StrSql = "SELECT distinct A.LocationCode , a.LocationName FROM  Tbl_Location a where a.LocationCode<>'' ";
                        SW.SWComSearch(StrSql, "Location", "A.LocationCode", "a.LocationName", this, "where", "Location Code", "Location Name", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "DCNO":

                        String StrSql1 = " select desmemono,itemcode,POQuantity from productionreq where itemcode ='" + GridBomMaterial.CurrentRow.Cells[0].Value + "' and accyear = '" + MdlAuto.StrAccYear + "' ";

                        SW.SWComSearch(StrSql1, "DCNO", "desmemono", "itemcode", this, "where", "Desmemo No", "Item Code", "ASC", "POQuantity", "Quantity", "", "", "", "", "", "", "", "", "", 0, "");

                        break;

                    case "JobOrder":
                        if (CmbItemType.Text == "FG")
                        {
                            if (CmpAssembly.Text == "Bom Assembly")
                            {
                                SW.SWComSearch("select a.JobCardNo,b.JobCardDate,b.ItemCode,c.ItemName, c.CustomerPartNo,b.JobCardNo,a.Qty from tbl_scstock  a ,tbl_jobcard b, Tbl_itemhd c where a.JobCardNo=b.JobCardNo and b.itemcode=c.itemcode and Qty>0 and b.LocationCode = '" + TxtLocationCode.Text + "'  and b.Accyear='" + MdlAuto.StrAccYear + "' and a.ScCode='" + txtSCCode.Text + "' ", "JobOrder", "a.JobCardNo", "b.JobCardDate", this, "where", "Production Schedule No", "Production Schedule Date", "Desc", "b.ItemCode", "Item Code", "c.ItemName", "Item Name", "c.CustomerPartNo", "Customer Part No", "b.JobCardNo", "JobCard No", "a.Qty", "Quantity", "", 0, "");
                            }
                            else if (CmpAssembly.Text == "SemiFinished Assembly")
                            {
                                SW.SWComSearch("select a.JobCardNo,b.JobCardDate,b.ItemCode,c.ItemName, c.CustomerPartNo,b.JobCardNo,a.Qty from tbl_scstock  a ,tbl_jobcard b, Tbl_itemhd c where a.JobCardNo=b.JobCardNo and b.itemcode=c.itemcode and Qty>0 and b.LocationCode = '" + TxtLocationCode.Text + "'  and b.Accyear='" + MdlAuto.StrAccYear + "' and a.ScCode='" + txtSCCode.Text + "' ", "JobOrder", "a.JobCardNo", "b.JobCardDate", this, "where", "Production Schedule No", "Production Schedule Date", "Desc", "b.ItemCode", "Item Code", "c.ItemName", "Item Name", "c.CustomerPartNo", "Customer Part No", "b.JobCardNo", "JobCard No", "a.Qty", "Quantity", "", 0, "");
                            }
                            else
                            {
                               //SW.SWComSearch("select a.SubAssJobCardNo,a.JobOrderDt,a.ItemCode,a.ItemName,a.CustomerPartNo,a.JobCardNo,a.Quantity from (SELECT DISTINCT a.SubAssJobCardNo,a.JobOrderDt,a.ItemCode,a.ItemName,b.CustomerPartNo,a.JobCardNo,a.Quantity  from ViwJobCardPndnew a,Tbl_ItemHd b,Tbl_JobOrderDt c,Tbl_JobOrderHd d where a.ItemCode=b.ItemCode and a.LocationCode = '" + TxtLocationCode.Text + "'  and a.Accyear='" + MdlAuto.StrAccYear + "' and a.SubAssJobCardNo=c.GrdJobOrderNo and c.JobOrderNo = D.JobOrderNo and d.SchMonth=convert(varchar(3),datename(MONTH,GETDATE())) and (d.CarryForward is null or d.CarryForward=0) and (d.pClose is null or d.pClose=0)  union SELECT DISTINCT a.SubAssJobCardNo,a.JobOrderDt,a.ItemCode,a.ItemName,b.CustomerPartNo,a.JobCardNo,a.Quantity  from ViwJobCardPndnew a,Tbl_ItemHd b,Tbl_JobOrderDt c,Tbl_JobOrderHd d where a.ItemCode=b.ItemCode and a.LocationCode = '" + TxtLocationCode.Text + "'  and a.Accyear='" + MdlAuto.StrAccYear + "' and a.SubAssJobCardNo=c.GrdJobOrderNo and c.JobOrderNo = D.JobOrderNo and (d.CarryForward=1) and (d.pClose is null or d.pClose=0))a  ", "JobOrder", "a.SubAssJobCardNo", "a.JobOrderDt", this, "where", "Production Schedule No", "Production Schedule Date", "Desc", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "a.CustomerPartNo", "Customer Part No", "a.JobCardNo", "JobCard No", "a.Quantity", "Quantity", "", 0, "");
                                
                                SWNew.SWComSearch("USPS_ProReqCallsearch", "ProReqCallsearch", "JobOrder", TxtLocationCode.Text, SWOT_MFG.MdlAuto.StrAccYearNew, "", "", "", "", "", "", "");
                              
                                //SW.SWComSearch("select a.SubAssJobCardNo,a.JobOrderDt,a.ItemCode,a.ItemName,a.CustomerPartNo,a.JobCardNo,a.Quantity from ViwProdutionReq a ", "JobOrder", "a.SubAssJobCardNo", "a.JobOrderDt", this, "where", "Production Schedule No", "Production Schedule Date", "Desc", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "a.CustomerPartNo", "Customer Part No", "a.JobCardNo", "JobCard No", "a.Quantity", "Quantity", "", 0, "");
                            }
                        
                         
                            /// SW.SWComSearch("select a.SubAssJobCardNo,a.JobOrderDt,a.ItemCode,a.ItemName,a.CustomerPartNo from(SELECT DISTINCT a.SubAssJobCardNo,a.JobOrderDt,a.ItemCode,a.ItemName,b.CustomerPartNo  from ViwJobCardPnd a,Tbl_ItemHd b,Tbl_JobOrderDt c,Tbl_JobOrderHd d where a.ItemCode=b.ItemCode and a.LocationCode = '" + TxtLocationCode.Text + "'  and a.Accyear='" + MdlAuto.StrAccYear + "' and a.SubAssJobCardNo=c.GrdJobOrderNo and c.JobOrderNo = D.JobOrderNo and (d.pClose is null or d.pClose=0) union SELECT DISTINCT a.SubAssJobCardNo,a.JobOrderDt,a.ItemCode,a.ItemName,b.CustomerPartNo  from ViwJobCardPnd a,Tbl_ItemHd b,Tbl_JobOrderDt c,Tbl_JobOrderHd d where a.ItemCode=b.ItemCode and a.LocationCode = '" + TxtLocationCode.Text + "'  and a.Accyear='" + MdlAuto.StrAccYear + "' and a.SubAssJobCardNo=c.GrdJobOrderNo and c.JobOrderNo = D.JobOrderNo and (d.CarryForward=1) and (d.pClose is null or d.pClose=0))a  Where  Substring(ItemCode,0,3)='FG'", "JobOrder", "a.SubAssJobCardNo", "a.JobOrderDt", this, "where", "Production Schedule No", "Production Schedule Date", "Desc", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "a.CustomerPartNo", "Customer Part No", "", "", "", "", "", 0, "");
                        }
                        if (CmbItemType.Text == "Loose")
                        {
                            SW.SWComSearch("SELECT DISTINCT a.SubAssJobCardNo,a.JobOrderDt,a.ItemCode,a.ItemName,c.CustomerPartNo,a.JobCardNo,a.Quantity from ViwJobCardPndnew a,(select a.MainGroupCode,a.SubGroupCode, a.ItemCode  from Tbl_ItemApproval a,Tbl_BOMApproval b,Tbl_FlowProApproval c where a.ItemCode=b.ItemCode and a.ItemCode=c.ItemCode and b.ItemCode=c.ItemCode) as b,Tbl_ItemHd c where a.ItemCode=c.ItemCode and a.ItemCode=b.ItemCode and  b.MainGroupCode='FG'  and a.LocationCode = '" + TxtLocationCode.Text + "' and  right(a.SubAssJobCardNo,9)='" + MdlAuto.StrAccYearNew + "' ", "JobOrderLoose", "a.SubAssJobCardNo", "a.JobOrderDt", this, "where", "Production Schedule No", "Production Schedule Date", "Desc", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "c.CustomerPartNo", "Customer Part No", "a.JobCardNo", "JobCard No", "a.Quantity", "Quantity", "", 0, "");

                        }
                        else if (CmbItemType.Text == "Npd")
                        {
                            SW.SWComSearch("select a.SubAssJobCardNo,a.JobOrderDt,a.ItemCode,a.ItemName,a.CustomerPartNo,a.JobCardNo,a.Quantity from (SELECT DISTINCT a.SubAssJobCardNo,a.JobOrderDt,a.ItemCode,a.ItemName,b.CustomerPartNo,a.JobCardNo,a.Quantity from ViwJobCardPndnew a,Tbl_ItemHd b,Tbl_JobOrderDt c,Tbl_JobOrderHd d where a.ItemCode=b.ItemCode and a.LocationCode = '" + TxtLocationCode.Text + "'  and a.Accyear='" + MdlAuto.StrAccYear + "' and a.SubAssJobCardNo=c.GrdJobOrderNo and c.JobOrderNo = D.JobOrderNo and d.SchMonth=convert(varchar(3),datename(MONTH,GETDATE())) and (d.CarryForward is null or d.CarryForward=0) and (d.pClose is null or d.pClose=0) and  b.NPD='1' and a.JobCardNo  not in (select distinct JobCardNo from Tbl_productionReqHd where JobCardNo=a.JobCardNo) union SELECT DISTINCT a.SubAssJobCardNo,a.JobOrderDt,a.ItemCode,a.ItemName,b.CustomerPartNo,a.JobCardNo,a.Quantity from ViwJobCardPndnew a,Tbl_ItemHd b,Tbl_JobOrderDt c,Tbl_JobOrderHd d where a.ItemCode=b.ItemCode and a.LocationCode = '" + TxtLocationCode.Text + "'  and a.Accyear='" + MdlAuto.StrAccYear + "' and a.SubAssJobCardNo=c.GrdJobOrderNo and c.JobOrderNo = D.JobOrderNo and (d.CarryForward=1) and (d.pClose is null or d.pClose=0)and b.NPD='1')a ", "JobOrder", "a.SubAssJobCardNo", "a.JobOrderDt", this, "", "Production Schedule No", "Production Schedule Date", "Desc", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "a.CustomerPartNo", "Customer Part No", "a.JobCardNo", "JobCard No", "a.Quantity", "Quantity", "", 0, "");

                        }
                        break;

                    case "SubCont":
                        SW.SWComSearch("Select Distinct SCcode,ScName from  Tbl_SCPOHd where 1=1", "SubCont", "SCcode", "ScName", this, "where", "SubCont Code", "SubCont Name", "Desc", "", "", "", " ", "", "", "", "", "", "", "", 0, "");
                      
                        break;
                    case "PoNo":
                        //SW.SWComSearch("Select a.PONo,a.Podt from Tbl_SCPOHd a,tbl_ScpoDt b where a.Pono=b.PONo and b.ItemCode='"+TxtItemCode.Text+"' and a.SCCode='" + txtSCCode.Text + "'", "PoNo", "a.PONo", "a.PODt", this, "where", "Purchase Order No", "Purchase Order Date", "Desc", "", "", "", " ", "", "", "", "", "", "", "", 0, "");
                        SW.SWComSearch("Select a.PONo,a.Podt from ViwSCPOAMD a where  a.ItemCode='" + TxtItemCode.Text + "' and a.SCCode='" + txtSCCode.Text + "' and a.LocationCode='" +TxtLocationCode.Text +"'", "PoNo", "a.PONo", "a.PODt", this, "where", "Purchase Order No", "Purchase Order Date", "Desc", "", "", "", " ", "", "", "", "", "", "", "", 0, "");

                        break;

                    case "ProdReqNo": 
                        string str1 = "Select ProdRequestNo,ProdRequestDate from Tbl_productionReqHd where 1=1";

                        if (TxtSItemCode.Text != "")
                        {
                            str1 = str1 + " and" + " " + "ItemCode=" + "'" + TxtSItemCode.Text + "'";
                        }
                        if (TxtSSubCode.Text != "")
                        {
                            str1 = str1 + " and" + " " + "SubContCode=" + "'" + TxtSSubCode.Text + "'";
                        }

                        SW.SWComSearch(str1, "ProdReqNo", "ProdRequestNo", "ProdRequestDate", this, "where", "Production Request No", "Production Request Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "ProdItemEdit":
                        string str2 = "select a.ItemCode,b.ItemName from Tbl_productionReqHd a,ViwItemAllDetails b where a.ItemCode=b.itemcode";

                        if (TxtSProdReqNo.Text != "")
                        {
                            str2 = str2 + " and" + " " + "a.ProdRequestNo=" + "'" + TxtSProdReqNo.Text + "'";
                        }
                        if (TxtSSubCode.Text != "")
                        {
                            str2 = str2 + " and" + " " + "a.SubContCode=" + "'" + TxtSSubCode.Text + "'";
                        }

                        SW.SWComSearch(str2, "ProdItemEdit", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "ProdSCEdit":
                        string str3 = "select a.SubContCode,b.PartyName from Tbl_productionReqHd a,Tbl_VendorHd b where a.SubContCode=b.PartyCode";

                        if (TxtSProdReqNo.Text != "")
                        {
                            str3 = str3 + " and" + " " + "a.ProdRequestNo=" + "'" + TxtSProdReqNo.Text + "'";
                        }
                        if (TxtSItemCode.Text != "")
                        {
                            str3 = str3 + " and" + " " + "a.ItemCode=" + "'" + TxtSItemCode.Text + "'";
                        }

                        SW.SWComSearch(str3, "ProdSCEdit", "a.SubContCode", "b.PartyName", this, "where", "SubContCode", "SubContName", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Operation":
                         if (CmbItemType.Text == "Npd")
                        {
                            SW.SWComSearch("select OperationCode, OperationName,ItemCode from Tbl_SCPoOp where PONo='" + TxtPoNo.Text + "'", "Operation", "OperationCode", "OperationName", this, "where", "Operation Code", "Operation Name", "Desc", "ItemCode", "Item Code", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("select distinct A.OpCode,b.OperationName,a.RetItemCode,a.RetItemName from tbl_FlowProcessDt A,Tbl_operation b where a.Opcode=b.OperationCode   and a.itemcode='" + TxtItemCode.Text + "'", "Operation", "A.OpCode", "b.OperationName", this, "where", "Operation Code", "Operation Name", "Desc", "a.RetItemCode", "ReturnItem Code", "a.RetItemName", "ReturnItem Name", "", "", "", "", "", "", "", 0, "");
                        }
                        break;



                    case "InnerItem":
                        SW.SWComSearch("select ItemCode,ItemName,UOM,CustomerPartNo from Tbl_ItemHd where MainGroup<>'FG' ", "InnerItem", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "UOM", "UOM", "CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", 0, "");
                        break;

                        
                    case "Sheet":                        
                            //SW.SWComSearch("select distinct ItemCode,ItemName,UOM,Sp7,Sp4,Sp1,CustomerPartNo from Tbl_ItemHd where ItemCode in (Select ItemCode from Tbl_ItemApproval) and MainGroup='RM'", "Sheet", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "UOM", "UOM", "Sp7", "Length", "Sp4", "Width", "Sp1", "Thickness", "CustomerPartNo", "Customer Part No", "", 0, ""); 
                        SW.SWComSearch("select distinct b.ItemCode,a.ItemName,b.UOM,a.Sp7,a.Sp4,a.Sp1,a.CustomerPartNo from Tbl_ItemHd a left join Tbl_SCStock b on  a.ItemCode=b.itemcode   left join Tbl_SCDcHd c on c.SubContCode=b.ScCode and c.DesMemoNo=b.DcNo where b.ItemCode in (Select ItemCode from Tbl_ItemApproval) and MainGroup='RM' and c.dctype='Warehouse' and b.ScCode='" + txtSCCode.Text + "'", "Sheet", "b.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.UOM", "UOM", "a.Sp7", "Length", "a.Sp4", "Width", "a.Sp1", "Thickness", "a.CustomerPartNo", "Customer Part No", "", 0, ""); 
                            break;
                    case "ScrapCode":
                        SW.SWComSearch("select ItemCode,ItemName,UOM,CustomerPartNo from Tbl_ItemHd where Category='Scrap' and (Standard='" + TxtStandard.Text + "' and Grade='" + txtGrade.Text + "' or Sp1='" + TxtThickness.Text + "') ", "ScrapCode", "ItemCode", "ItemName", this, "Where", "Item Code", "Item Name", "Desc", "UOM", "UOM", "CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", 0, "");
                     //   SW.SWComSearch("select ItemCode,ItemName,UOM,CustomerPartNo from Tbl_ItemHd where Category='Scrap' ", "ScrapCode", "ItemCode", "ItemName", this, "Where", "Item Code", "Item Name", "Desc", "UOM", "UOM", "CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", 0, "");
                         
                       break;

                    case "RetItem":
                       if (Convert.ToString(GridReturnItem.CurrentRow.Cells[0].Value) == "Finished")
                       {
                          /// SW.SWComSearch(" Select distinct ItemCode,itemName from viwitemAllDetails where itemcode='" +txtRetItemCode.Text + "'", "RetItem", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                           SW.SWComSearch(" select a.RetItemCode,a.RetItemName from Tbl_FlowProcessrev a ,ViwJobCard b  where a.RevNo=b.ProcessRevisionNo and a.ItemCode=b.itemcode and b.JobCardNo='" + TxtJobcardNo.Text + "'and a.itemcode='" + TxtItemCode.Text + "' and a.OpCode='" + txtOpCode.Text+ "'  ", "RetItem", "RetItemCode", "RetItemName", this, "where", "Ret Item Code", "Ret Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                       }
                       else if (Convert.ToString(GridReturnItem.CurrentRow.Cells[0].Value) == "Scrap")
                       {
                           /// SW.SWComSearch(" Select distinct ItemCode,itemName from viwitemAllDetails where itemcode='" +txtRetItemCode.Text + "'", "RetItem", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                           SW.SWComSearch("select a.ScrapCode,b.ItemName ScrapName,c.Scrap from Tbl_FlowProcessHd a,Tbl_FlowProcessrev c, tbl_itemhd b  where a.ScrapCode=b.ItemCode and a.ItemCode=c.ItemCode and a.ItemCode='" + TxtItemCode.Text + "'", "RetItem", "a.ScrapCode", "b.ItemName", this, "where", "Scrap Code", "Scrap Name", "Desc", "c.Scrap", "Scrap", "", "", "", "", "", "", "", "", "", 0, "");
                       }
                       else
                       {
                           SW.SWComSearch("select distinct ItemCode,ItemName from Tbl_ItemHd", "RetItem", "ItemCode", "ItemName", this, "", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");                      
                       }
                        break;
                    case "Item":
                         if (CmbItemType.Text == "Loose")
                         {
                             SW.SWComSearch("Select a.partCode,B.CustomerPartNo,B.ItemName from Tbl_BomHd a,Tbl_ItemHd b where a.PartCode=b.itemcode and b.MainGroup<>'FG' ", "Item", "ItemCode", "CustomerPartNo", this, "Where", "Item Code", "Customer PartNo", "Desc", "ItemName", "Item Name", "", "", "", "", "", "", "", "", "", 0, "");
                         }
                         if (CmbItemType.Text == "Sub Assembly")
                         {
                             SW.SWComSearch("Select a.partCode,B.CustomerPartNo,B.ItemName from Tbl_BomHd a,Tbl_ItemHd b where a.PartCode=b.itemcode and b.MainGroup<>'FG' ", "Item", "ItemCode", "CustomerPartNo", this, "Where", "Item Code", "Customer PartNo", "Desc", "ItemName", "Item Name", "", "", "", "", "", "", "", "", "", 0, "");
                         }
                         else if (CmbItemType.Text == "Npd")
                         {
                             SW.SWComSearch("Select a.partCode,B.CustomerPartNo,B.ItemName from Tbl_BomHd a,Tbl_ItemHd b where a.PartCode=b.itemcode and b.MainGroup<>'FG' and b.NPD='1' ", "Item", "ItemCode", "CustomerPartNo", this, "Where", "Item Code", "Customer PartNo", "Desc", "ItemName", "Item Name", "", "", "", "", "", "", "", "", "", 0, "");
                         }
                            break;
                    case "JobcardNo":

                            SW.SWComSearch("select distinct JobCardNo,Qty from ViwProdLooseReq where ItemCode='" + TxtItemCode.Text + "' ", "JobcardNo", "JobCardNo", "Qty", this, "where", "JobCard No", "JobCard Qty", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            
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

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {


                    case "JobOrder":
                        DataTable DtBomew = new DataTable();
                        DataTable DtBomHS = new DataTable();
                        txtPrdSchNo.Text = FrmViewNew.listvar.Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length));
                        txtPrdSchDate.Text = Convert.ToDateTime(FrmViewNew.ListSubVar).ToString("dd/MM/yyyy");
                        TxtItemCode.Text = FrmViewNew.ListSubVar1;
                        TxtItemName.Text = FrmViewNew.ListSubVar2;
                        TxtJobcardNo.Text = FrmViewNew.ListSubVar4;
                        TxtSchQty.Text = SW.SWGet_Name("JobCardQty", "Tbl_JobCard", "jobcardno", TxtJobcardNo.Text);
                        txtPrdReqQty.Text = FrmViewNew.ListSubVar5;
                        TxtPendingQty.Text = FrmViewNew.ListSubVar5;
                        if (CmpAssembly.Text == "SemiFinished Assembly")
                        {
                            DtBomew = BL.SelectProdRequest("FillBomAssmly", TxtItemCode.Text, txtOpCode.Text, "", TxtLocationCode.Text);
                            if (DtBomew.Rows.Count > 0)
                            {
                                GridBomMaterial.Rows.Clear();
                                for (int i = 0; i < DtBomew.Rows.Count; i++)
                                {
                                    GridBomMaterial.Rows.Add();
                                    GridBomMaterial.Rows[i].Cells[0].Value = DtBomew.Rows[i]["MaterialCode"].ToString();
                                    GridBomMaterial.Rows[i].Cells[1].Value = DtBomew.Rows[i]["MaterialName"].ToString();
                                    GridBomMaterial.Rows[i].Cells[2].Value = DtBomew.Rows[i]["Quantity"].ToString();
                                    if (CmpAssembly.Text == "Bom Assembly")
                                    {
                                        DtBomHS = BL.SelectProdRequest("WarehouseStockAssembl", txtSCCode.Text, DtBomew.Rows[i]["MaterialCode"].ToString(), TxtJobcardNo.Text, TxtLocationCode.Text);
                                    }
                                    else if (CmpAssembly.Text == "SemiFinished Assembly")
                                    {
                                        DtBomHS = BL.SelectProdRequest("WarehouseStocksemi", txtSCCode.Text, DtBomew.Rows[i]["MaterialCode"].ToString(), TxtJobcardNo.Text, TxtLocationCode.Text);
                                    }
                                    else
                                    {
                                        DtBomHS = BL.SelectProdRequest("WarehouseStock", txtSCCode.Text, DtBomew.Rows[i]["MaterialCode"].ToString(), TxtJobcardNo.Text, TxtLocationCode.Text);


                                    }

                                    if (DtBomHS.Rows.Count > 0)
                                    {
                                        GridBomMaterial.Rows[i].Cells[4].Value = DtBomHS.Rows[0]["Qty"].ToString();
                                    }
                                    else
                                    {//GridBomMaterial.Rows[i].Cells[3].Value = DtBom.Rows[i]["NeedQty"].ToString();
                                        GridBomMaterial.Rows[i].Cells[4].Value = "0.00";
                                    }
                                    double bomQty = 0.00, NeedQty = 0.00, Qty = 0.00;

                                    bomQty = Convert.ToDouble(GridBomMaterial.Rows[i].Cells[2].Value);
                                    Qty = Convert.ToDouble(txtPrdReqQty.Text);
                                    NeedQty = bomQty * Qty;
                                    GridBomMaterial.Rows[i].Cells[3].Value = NeedQty.ToString();


                                }

                            }
                        }
                        else
                        {
                            DtBomew = BL.SelectProdRequest("FillBom", TxtItemCode.Text, txtPrdReqQty.Text, "", TxtLocationCode.Text);
                            if (DtBomew.Rows.Count > 0)
                            {
                                GridBomMaterial.Rows.Clear();
                                for (int i = 0; i < DtBomew.Rows.Count; i++)
                                {
                                    GridBomMaterial.Rows.Add();
                                    GridBomMaterial.Rows[i].Cells[0].Value = DtBomew.Rows[i]["MaterialCode"].ToString();
                                    GridBomMaterial.Rows[i].Cells[1].Value = DtBomew.Rows[i]["MaterialName"].ToString();
                                    GridBomMaterial.Rows[i].Cells[2].Value = DtBomew.Rows[i]["Quantity"].ToString();
                                    if (CmpAssembly.Text == "Bom Assembly")
                                    {
                                        DtBomHS = BL.SelectProdRequest("WarehouseStockAssembl", txtSCCode.Text, DtBomew.Rows[i]["MaterialCode"].ToString(), TxtJobcardNo.Text, TxtLocationCode.Text);
                                    }
                                    else
                                    {
                                        DtBomHS = BL.SelectProdRequest("WarehouseStock", txtSCCode.Text, DtBomew.Rows[i]["MaterialCode"].ToString(), TxtJobcardNo.Text, TxtLocationCode.Text);


                                    }

                                    if (DtBomHS.Rows.Count > 0)
                                    {
                                        GridBomMaterial.Rows[i].Cells[4].Value = DtBomHS.Rows[0]["Qty"].ToString();
                                    }
                                    else
                                    {//GridBomMaterial.Rows[i].Cells[3].Value = DtBom.Rows[i]["NeedQty"].ToString();
                                        GridBomMaterial.Rows[i].Cells[4].Value = "0.00";
                                    }
                                    double bomQty = 0.00, NeedQty = 0.00, Qty = 0.00;

                                    bomQty = Convert.ToDouble(GridBomMaterial.Rows[i].Cells[2].Value);
                                    Qty = Convert.ToDouble(txtPrdReqQty.Text);
                                    NeedQty = bomQty * Qty;
                                    GridBomMaterial.Rows[i].Cells[3].Value = NeedQty.ToString();


                                }

                            }
                        }
                        // txtPrdReqQty.Text = SW.SWGet_Name("Quantity", "ViwJobCardPnd", "SubAssJobCardNo", FrmView.listvar);
                        //txtPrdReqQty.Text = "0.00";
                        //TxtSchQty.Enabled = false;
                        //txtPrdReqQty.Enabled = false;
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


                    case "ScrapCode":
                        TxtScrapCode.Text = FrmView.listvar;
                        TxtScrapItemName.Text = FrmView.ListSubVar;
                        break;

                    case"DCNO":

                        textBox1.Text = FrmView.listvar;

                        break;


                    case "ProdReqNo":
                        TxtSProdReqNo.Text = FrmView.listvar;
                        break;
                    case "ProdItemEdit":
                        TxtSItemCode.Text = FrmView.listvar;
                        break;
                    case "ProdSCEdit":
                        TxtSSubCode.Text = FrmView.listvar;
                        break;
                    case "JobcardNo":
                        TxtJobcardNo.Text = FrmView.listvar;
                        TxtPendingQty.Text = FrmView.ListSubVar;
                        txtPrdReqQty.Text = FrmView.ListSubVar;
                        TxtSchQty.Text=SW.SWGet_Name("JobCardQty", "Tbl_JobCard", "jobcardno", TxtJobcardNo.Text);
                        DataTable DtBom = new DataTable();
                        DataTable DtBom1 = new DataTable();
                        DtBom = BL.SelectProdRequest("FillBom", TxtItemCode.Text, txtPrdReqQty.Text, "", TxtLocationCode.Text);
                        if (DtBom.Rows.Count > 0)
                        {
                            GridBomMaterial.Rows.Clear();
                            for (int i = 0; i < DtBom.Rows.Count; i++)
                             {
                                 GridBomMaterial.Rows.Add();
                                 GridBomMaterial.Rows[i].Cells[0].Value = DtBom.Rows[i]["MaterialCode"].ToString();
                                 GridBomMaterial.Rows[i].Cells[1].Value = DtBom.Rows[i]["MaterialName"].ToString();
                                 GridBomMaterial.Rows[i].Cells[2].Value = DtBom.Rows[i]["Quantity"].ToString();
                                 if (CmpAssembly.Text == "Bom Assembly")
                                 {
                                     DtBom1 = BL.SelectProdRequest("WarehouseStockAssembl", txtSCCode.Text, DtBom.Rows[i]["MaterialCode"].ToString(), TxtJobcardNo.Text, TxtLocationCode.Text);
                                 }
                                 else
                                 {

                                     DtBom1 = BL.SelectProdRequest("WarehouseStock", txtSCCode.Text, DtBom.Rows[i]["MaterialCode"].ToString(), TxtJobcardNo.Text, TxtLocationCode.Text);
                                 }
                                 if (DtBom1.Rows.Count > 0)
                                 {
                                     GridBomMaterial.Rows[i].Cells[4].Value = DtBom1.Rows[0]["Qty"].ToString();
                                 }
                                 else
                                 {//GridBomMaterial.Rows[i].Cells[3].Value = DtBom.Rows[i]["NeedQty"].ToString();
                                     GridBomMaterial.Rows[i].Cells[4].Value = "0.00";
                                 }
                                 double bomQty = 0.00, NeedQty = 0.00, Qty = 0.00;

                                 bomQty = Convert.ToDouble(GridBomMaterial.Rows[i].Cells[2].Value);
                                 Qty = Convert.ToDouble(txtPrdReqQty.Text);
                                 NeedQty = bomQty * Qty;
                                 GridBomMaterial.Rows[i].Cells[3].Value = NeedQty.ToString();
                                 //TxtSchQty.Enabled = false;
                                 //txtPrdReqQty.Enabled = false;
                             }
                        }
                       // txtPrdReqQty.Text = SW.SWGet_Name("Quantity", "ViwJobCardPnd", "SubAssJobCardNo", FrmView.listvar);
                        
                        break;
                    case "InnerItem":
                        int RowCount = GrdIssueItem.RowCount;
                        if ((GrdIssueItem.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReapted(GrdIssueItem, FrmView.listvar, 0))
                            {
                                string BomPart = SW.SWGet_Name("PartCode", "Tbl_BomHd", "PartCode", FrmView.listvar);
                                if (Convert.ToString(BomPart) != "")
                                {
                                    MessageBox.Show("This item have bom,please update", SW.strCompanyName);
                                    return;
                                }
                                RowCount = GrdIssueItem.RowCount;
                                GrdIssueItem.Rows.Add();
                                GrdIssueItem.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                                GrdIssueItem.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                                GrdIssueItem.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar1;
                                GrdIssueItem.Rows[RowCount - 1].Cells[4].Value = SW.SWGet_Name("Sp7", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                                GrdIssueItem.Rows[RowCount - 1].Cells[5].Value = SW.SWGet_Name("Sp4", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                                GrdIssueItem.Rows[RowCount - 1].Cells[6].Value = SW.SWGet_Name("Sp1", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                                GrdIssueItem.Rows[RowCount - 1].Cells[8].Value = "Component";
                                GrdIssueItem.Rows[RowCount - 1].Cells[3].Selected = true;
                                GrdIssueItem.CurrentCell = GrdIssueItem.Rows[RowCount - 1].Cells[3];
                            }
                            else
                            {
                                MessageBox.Show("Item Code Already Exist", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReapted(GrdIssueItem, FrmView.listvar, 0))
                            {
                                string BomPart = SW.SWGet_Name("PartCode", "Tbl_BomHd", "PartCode", FrmView.listvar);
                                if (Convert.ToString(BomPart) != "")
                                {
                                    MessageBox.Show("This item have bom,please update", SW.strCompanyName);
                                    return;
                                }
                                RowCount = GrdIssueItem.RowCount;
                                GrdIssueItem.CurrentRow.Cells[0].Value = FrmView.listvar;
                                GrdIssueItem.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                                GrdIssueItem.CurrentRow.Cells[2].Value = FrmView.ListSubVar1;
                                GrdIssueItem.CurrentRow.Cells[4].Value = SW.SWGet_Name("Sp7", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                                GrdIssueItem.CurrentRow.Cells[5].Value = SW.SWGet_Name("Sp4", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                                GrdIssueItem.CurrentRow.Cells[6].Value = SW.SWGet_Name("Sp1", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                                GrdIssueItem.CurrentRow.Cells[8].Value = "Component";
                                GrdIssueItem.CurrentRow.Cells[3].Selected = true;
                                GrdIssueItem.CurrentCell = GrdIssueItem.CurrentRow.Cells[3];
                            }
                            else
                            {
                                MessageBox.Show("Item Code Already Exist", SW.strCompanyName);
                            }
                        }
                        break;


                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        CmbItemType.Text = "FG";
                        CodeGen();
                        break;

                    case "SubCont":
                        txtSCCode.Text = FrmView.listvar;
                        txtScName.Text = FrmView.ListSubVar;
                        TxtItemCode.Clear();
                        TxtItemName.Clear();
                        TxtPoNo.Clear();
                        TxtPoDate.Clear();
                        txtPrdSchNo.Clear();
                        txtPrdSchDate.Clear();
                        txtPrdReqQty.Clear();
                        GridBomMaterial.Rows.Clear();
                        GrdIssueItem.Rows.Clear();
                        GridReturnItem.Rows.Clear();
                        GridSheet.Rows.Clear();
                        DtData5.Rows.Clear();
                        DtData6.Rows.Clear();
                       
                        break;
                    case "Item":
                          DataTable DtBom2=new DataTable();
                        DataTable DtBom3 = new DataTable();
                        TxtItemCode.Text = FrmView.listvar;
                        TxtItemName.Text= FrmView.ListSubVar;

                        if (CmpAssembly.Text == "SemiFinished Assembly")
                        {
                            DtBom2 = BL.SelectProdRequest("FillBomAssmly", TxtItemCode.Text, txtOpCode.Text, "", TxtLocationCode.Text);
                            if (DtBom2.Rows.Count > 0)
                            {
                                GridBomMaterial.Rows.Clear();
                                for (int i = 0; i < DtBom2.Rows.Count; i++)
                                {
                                    GridBomMaterial.Rows.Add();
                                    GridBomMaterial.Rows[i].Cells[0].Value = DtBom2.Rows[i]["MaterialCode"].ToString();
                                    GridBomMaterial.Rows[i].Cells[1].Value = DtBom2.Rows[i]["MaterialName"].ToString();
                                    GridBomMaterial.Rows[i].Cells[2].Value = DtBom2.Rows[i]["Quantity"].ToString();
                                    if (CmpAssembly.Text == "Bom Assembly")
                                    {
                                        DtBom3 = BL.SelectProdRequest("WarehouseStockAssembl", txtSCCode.Text, DtBom2.Rows[i]["MaterialCode"].ToString(), TxtJobcardNo.Text, TxtLocationCode.Text);
                                    }
                                    else if (CmpAssembly.Text == "SemiFinished Assembly")
                                    {
                                        DtBom3 = BL.SelectProdRequest("WarehouseStocksemi", txtSCCode.Text, DtBom2.Rows[i]["MaterialCode"].ToString(), TxtJobcardNo.Text, TxtLocationCode.Text);
                                    }
                                    else
                                    {
                                        DtBom3 = BL.SelectProdRequest("WarehouseStock", txtSCCode.Text, DtBom2.Rows[i]["MaterialCode"].ToString(), TxtJobcardNo.Text, TxtLocationCode.Text);


                                    }

                                    if (DtBom3.Rows.Count > 0)
                                    {
                                        GridBomMaterial.Rows[i].Cells[4].Value = DtBom3.Rows[0]["Qty"].ToString();
                                    }
                                    else
                                    {//GridBomMaterial.Rows[i].Cells[3].Value = DtBom.Rows[i]["NeedQty"].ToString();
                                        GridBomMaterial.Rows[i].Cells[4].Value = "0.00";
                                    }
                                    double bomQty = 0.00, NeedQty = 0.00, Qty = 0.00;

                                    bomQty = Convert.ToDouble(GridBomMaterial.Rows[i].Cells[2].Value);
                                    Qty = Convert.ToDouble(txtPrdReqQty.Text);
                                    NeedQty = bomQty * Qty;
                                    GridBomMaterial.Rows[i].Cells[3].Value = NeedQty.ToString();


                                }

                            }
                        }
                        else
                        {
                            DtBom2 = BL.SelectProdRequest("FillBom", TxtItemCode.Text, txtPrdReqQty.Text, "", TxtLocationCode.Text);
                            if (DtBom2.Rows.Count > 0)
                            {
                                GridBomMaterial.Rows.Clear();
                                for (int i = 0; i < DtBom2.Rows.Count; i++)
                                {
                                    GridBomMaterial.Rows.Add();
                                    GridBomMaterial.Rows[i].Cells[0].Value = DtBom2.Rows[i]["MaterialCode"].ToString();
                                    GridBomMaterial.Rows[i].Cells[1].Value = DtBom2.Rows[i]["MaterialName"].ToString();
                                    GridBomMaterial.Rows[i].Cells[2].Value = DtBom2.Rows[i]["Quantity"].ToString();
                                    if (CmpAssembly.Text == "Bom Assembly")
                                    {
                                        DtBom3 = BL.SelectProdRequest("WarehouseStockAssembl", txtSCCode.Text, DtBom2.Rows[i]["MaterialCode"].ToString(), TxtJobcardNo.Text, TxtLocationCode.Text);
                                    }
                                    else
                                    {
                                        DtBom3 = BL.SelectProdRequest("WarehouseStock", txtSCCode.Text, DtBom2.Rows[i]["MaterialCode"].ToString(), TxtJobcardNo.Text, TxtLocationCode.Text);


                                    }

                                    if (DtBom3.Rows.Count > 0)
                                    {
                                        GridBomMaterial.Rows[i].Cells[4].Value = DtBom3.Rows[0]["Qty"].ToString();
                                    }
                                    else
                                    {//GridBomMaterial.Rows[i].Cells[3].Value = DtBom.Rows[i]["NeedQty"].ToString();
                                        GridBomMaterial.Rows[i].Cells[4].Value = "0.00";
                                    }
                                    double bomQty = 0.00, NeedQty = 0.00, Qty = 0.00;

                                    bomQty = Convert.ToDouble(GridBomMaterial.Rows[i].Cells[2].Value);
                                    Qty = Convert.ToDouble(txtPrdReqQty.Text);
                                    NeedQty = bomQty * Qty;
                                    GridBomMaterial.Rows[i].Cells[3].Value = NeedQty.ToString();


                                }

                            }
                        }
                        //DtBom2 = BL.SelectProdRequest("FillBom", TxtItemCode.Text, txtPrdReqQty.Text,"");
                        //if (DtBom2.Rows.Count > 0)
                        //{
                        //    GridBomMaterial.Rows.Clear();
                        //    for (int i = 0; i < DtBom2.Rows.Count; i++)
                        //     {
                        //         GridBomMaterial.Rows.Add();
                        //         GridBomMaterial.Rows[i].Cells[0].Value = DtBom2.Rows[i]["MaterialCode"].ToString();
                        //         GridBomMaterial.Rows[i].Cells[1].Value = DtBom2.Rows[i]["MaterialName"].ToString();
                        //         GridBomMaterial.Rows[i].Cells[2].Value = DtBom2.Rows[i]["Quantity"].ToString();
                        //         if (CmpAssembly.Text == "Bom Assembly")
                        //         {
                        //             DtBom3 = BL.SelectProdRequest("WarehouseStockAssembl", txtSCCode.Text, DtBom2.Rows[i]["MaterialCode"].ToString(), TxtJobcardNo.Text);
                                    
                        //         }
                        //         else
                        //         {
                        //             DtBom3 = BL.SelectProdRequest("WarehouseStock", txtSCCode.Text, DtBom2.Rows[i]["MaterialCode"].ToString(), TxtJobcardNo.Text);
                                  
                        //         }
                               
                        //         if (DtBom3.Rows.Count > 0)
                        //         {
                        //             GridBomMaterial.Rows[i].Cells[4].Value = DtBom3.Rows[i]["Qty"].ToString();
                        //         }
                        //         else
                        //         {
                        //             GridBomMaterial.Rows[i].Cells[4].Value = "0.00";
                        //         }
                        //     }
                        //}
                        txtPrdReqQty.Text = "0.00";
                         TxtPoNo.Clear();
                        TxtPoDate.Clear();
                        txtPrdSchNo.Clear();
                        txtPrdSchDate.Clear();
                        txtPrdReqQty.Clear();
                        GridBomMaterial.Rows.Clear();
                        GrdIssueItem.Rows.Clear();
                        GridReturnItem.Rows.Clear();
                        GridSheet.Rows.Clear();
                        DtData5.Rows.Clear();
                        DtData6.Rows.Clear();
                        break;
                    case "PoNo":

                        TxtPoNo.Text = FrmView.listvar;
                        TxtPoDate.Text = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                        break;

                    case "JobOrder":
                        DataTable DtBomew=new DataTable();
                        DataTable DtBomHS = new DataTable();
                       txtPrdSchNo.Text = FrmView.listvar.Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length));
                        txtPrdSchDate.Text = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                        TxtItemCode.Text = FrmView.ListSubVar1;
                        TxtItemName.Text = FrmView.ListSubVar2;
                        TxtJobcardNo.Text = FrmView.ListSubVar4;
                        TxtSchQty.Text = SW.SWGet_Name("JobCardQty", "Tbl_JobCard", "jobcardno", TxtJobcardNo.Text);
                        txtPrdReqQty.Text = FrmView.ListSubVar5;
                        TxtPendingQty.Text = FrmView.ListSubVar5;
                        if (CmpAssembly.Text == "SemiFinished Assembly")
                        {
                            DtBomew = BL.SelectProdRequest("FillBomAssmly", TxtItemCode.Text, txtOpCode.Text, "", TxtLocationCode.Text);
                            if (DtBomew.Rows.Count > 0)
                            {
                                GridBomMaterial.Rows.Clear();
                                for (int i = 0; i < DtBomew.Rows.Count; i++)
                                {
                                    GridBomMaterial.Rows.Add();
                                    GridBomMaterial.Rows[i].Cells[0].Value = DtBomew.Rows[i]["MaterialCode"].ToString();
                                    GridBomMaterial.Rows[i].Cells[1].Value = DtBomew.Rows[i]["MaterialName"].ToString();
                                    GridBomMaterial.Rows[i].Cells[2].Value = DtBomew.Rows[i]["Quantity"].ToString();
                                    if (CmpAssembly.Text == "Bom Assembly")
                                    {
                                        DtBomHS = BL.SelectProdRequest("WarehouseStockAssembl", txtSCCode.Text, DtBomew.Rows[i]["MaterialCode"].ToString(), TxtJobcardNo.Text, TxtLocationCode.Text);
                                    }
                                    else if (CmpAssembly.Text == "SemiFinished Assembly")
                                    {
                                        DtBomHS = BL.SelectProdRequest("WarehouseStocksemi", txtSCCode.Text, DtBomew.Rows[i]["MaterialCode"].ToString(), TxtJobcardNo.Text, TxtLocationCode.Text);
                                    }
                                    else
                                    {
                                        DtBomHS = BL.SelectProdRequest("WarehouseStock", txtSCCode.Text, DtBomew.Rows[i]["MaterialCode"].ToString(), TxtJobcardNo.Text, TxtLocationCode.Text);


                                    }

                                    if (DtBomHS.Rows.Count > 0)
                                    {
                                        GridBomMaterial.Rows[i].Cells[4].Value = DtBomHS.Rows[0]["Qty"].ToString();
                                    }
                                    else
                                    {//GridBomMaterial.Rows[i].Cells[3].Value = DtBom.Rows[i]["NeedQty"].ToString();
                                        GridBomMaterial.Rows[i].Cells[4].Value = "0.00";
                                    }
                                    double bomQty = 0.00, NeedQty = 0.00, Qty = 0.00;

                                    bomQty = Convert.ToDouble(GridBomMaterial.Rows[i].Cells[2].Value);
                                    Qty = Convert.ToDouble(txtPrdReqQty.Text);
                                    NeedQty = bomQty * Qty;
                                    GridBomMaterial.Rows[i].Cells[3].Value = NeedQty.ToString();


                                }

                            }
                        }
                        else
                        {
                            DtBomew = BL.SelectProdRequest("FillBom", TxtItemCode.Text, txtPrdReqQty.Text, "", TxtLocationCode.Text);
                            if (DtBomew.Rows.Count > 0)
                            {
                                GridBomMaterial.Rows.Clear();
                                for (int i = 0; i < DtBomew.Rows.Count; i++)
                                {
                                    GridBomMaterial.Rows.Add();
                                    GridBomMaterial.Rows[i].Cells[0].Value = DtBomew.Rows[i]["MaterialCode"].ToString();
                                    GridBomMaterial.Rows[i].Cells[1].Value = DtBomew.Rows[i]["MaterialName"].ToString();
                                    GridBomMaterial.Rows[i].Cells[2].Value = DtBomew.Rows[i]["Quantity"].ToString();
                                    if (CmpAssembly.Text == "Bom Assembly")
                                    {
                                        DtBomHS = BL.SelectProdRequest("WarehouseStockAssembl", txtSCCode.Text, DtBomew.Rows[i]["MaterialCode"].ToString(), TxtJobcardNo.Text, TxtLocationCode.Text);
                                    }
                                    else
                                    {
                                        DtBomHS = BL.SelectProdRequest("WarehouseStock", txtSCCode.Text, DtBomew.Rows[i]["MaterialCode"].ToString(), TxtJobcardNo.Text, TxtLocationCode.Text);


                                    }

                                    if (DtBomHS.Rows.Count > 0)
                                    {
                                        GridBomMaterial.Rows[i].Cells[4].Value = DtBomHS.Rows[0]["Qty"].ToString();
                                    }
                                    else
                                    {//GridBomMaterial.Rows[i].Cells[3].Value = DtBom.Rows[i]["NeedQty"].ToString();
                                        GridBomMaterial.Rows[i].Cells[4].Value = "0.00";
                                    }
                                    double bomQty = 0.00, NeedQty = 0.00, Qty = 0.00;

                                    bomQty = Convert.ToDouble(GridBomMaterial.Rows[i].Cells[2].Value);
                                    Qty = Convert.ToDouble(txtPrdReqQty.Text);
                                    NeedQty = bomQty * Qty;
                                    GridBomMaterial.Rows[i].Cells[3].Value = NeedQty.ToString();


                                }

                            }
                        }
                       // txtPrdReqQty.Text = SW.SWGet_Name("Quantity", "ViwJobCardPnd", "SubAssJobCardNo", FrmView.listvar);
                        //txtPrdReqQty.Text = "0.00";
                        //TxtSchQty.Enabled = false;
                        //txtPrdReqQty.Enabled = false;
                        break;


                    case "RetItem":
                        int RowCount2 = GridReturnItem.RowCount;
                          if ((GridReturnItem.CurrentCell.RowIndex + 1) == RowCount2)
                        {
                            if (SW.SWGridCheckReapted(GridReturnItem, FrmView.listvar, 1))
                            {

                                RowCount2 = GridReturnItem.RowCount;
                                GridReturnItem.Rows.Add();
                                GridReturnItem.Rows[RowCount2 - 1].Cells[1].Value = FrmView.listvar;
                                GridReturnItem.Rows[RowCount2 - 1].Cells[2].Value = FrmView.ListSubVar;
                                //GridReturnItem.Rows[RowCount2 - 1].Cells[3].Selected = true;
                                if (Convert.ToString(GridReturnItem.CurrentRow.Cells[0].Value) == "Finished")
                                {
                                    GridReturnItem.Rows[RowCount2 - 1].Cells[3].Value = txtPrdReqQty.Text;
                                }
                                else if (Convert.ToString(GridReturnItem.CurrentRow.Cells[0].Value) == "Scrap")
                                {
                                    if (FrmView.ListSubVar1 != "" && txtPrdReqQty.Text != "")
                                    {
                                        GridReturnItem.Rows[RowCount2 - 1].Cells[3].Value = Convert.ToDouble(txtPrdReqQty.Text) * Convert.ToDouble(FrmView.ListSubVar1);
                                    }
                                    else
                                    {
                                        GridReturnItem.CurrentRow.Cells[3].Value = 0;
                                    }
                                }
                                else
                                {
                                    GridReturnItem.Rows[RowCount2 - 1].Cells[3].Value = txtPrdReqQty.Text;
                                }
                                GridReturnItem.CurrentCell = GridReturnItem.Rows[RowCount2 - 1].Cells[3];
                            }
                            else
                            {
                                MessageBox.Show("Item Code Already Exist", SW.strCompanyName);
                            }
                        }
                        else
                        {

                            if (SW.SWGridCheckReapted(GridReturnItem, FrmView.listvar, 1))
                            {

                                RowCount = GridReturnItem.RowCount;
                                GridReturnItem.CurrentRow.Cells[1].Value = FrmView.listvar;
                                GridReturnItem.CurrentRow.Cells[2].Value = FrmView.ListSubVar;
                                //Double a = Convert.ToDouble(FrmView.ListSubVar1);
                                //GridReturnItem.CurrentRow.Cells[3].Selected = true;
                                if (Convert.ToString(GridReturnItem.CurrentRow.Cells[0].Value) == "Finished")
                                {
                                    GridReturnItem.CurrentRow.Cells[3].Value = txtPrdReqQty.Text;
                                }
                                else if (Convert.ToString(GridReturnItem.CurrentRow.Cells[0].Value) == "Scrap")
                                {
                                    if (FrmView.ListSubVar1 != "" && txtPrdReqQty.Text != "")
                                    {
                                        GridReturnItem.CurrentRow.Cells[3].Value = Convert.ToDouble(txtPrdReqQty.Text) * Convert.ToDouble(FrmView.ListSubVar1);
                                    }
                                    else
                                    {
                                        GridReturnItem.CurrentRow.Cells[3].Value = 0;
                                    }
                                }
                                else
                                {
                                    GridReturnItem.CurrentRow.Cells[3].Value = txtPrdReqQty.Text;
                                }
                                GridReturnItem.CurrentCell = GridReturnItem.CurrentRow.Cells[3];
                            }
                            else
                            {
                                MessageBox.Show("Item Code Already Exist", SW.strCompanyName);
                            }
                        }
                        break;

                    case "Operation":
                        txtOpCode.Text = FrmView.listvar;
                        txtOpName.Text = FrmView.ListSubVar;
                        txtRetItemCode.Text = FrmView.ListSubVar1;
                        if (CmpAssembly.Text == "SemiFinished Assembly")
                        {
                            DtBomew = BL.SelectProdRequest("FillBomAssmly", TxtItemCode.Text, txtOpCode.Text, "", TxtLocationCode.Text);
                            if (DtBomew.Rows.Count > 0)
                            {
                                GridBomMaterial.Rows.Clear();
                                for (int i = 0; i < DtBomew.Rows.Count; i++)
                                {
                                    GridBomMaterial.Rows.Add();
                                    GridBomMaterial.Rows[i].Cells[0].Value = DtBomew.Rows[i]["MaterialCode"].ToString();
                                    GridBomMaterial.Rows[i].Cells[1].Value = DtBomew.Rows[i]["MaterialName"].ToString();
                                    GridBomMaterial.Rows[i].Cells[2].Value = DtBomew.Rows[i]["Quantity"].ToString();
                                    if (CmpAssembly.Text == "Bom Assembly")
                                    {
                                        DtBomHS = BL.SelectProdRequest("WarehouseStockAssembl", txtSCCode.Text, DtBomew.Rows[i]["MaterialCode"].ToString(), TxtJobcardNo.Text, TxtLocationCode.Text);
                                    }
                                    else if (CmpAssembly.Text == "SemiFinished Assembly")
                                    {
                                        DtBomHS = BL.SelectProdRequest("WarehouseStocksemi", txtSCCode.Text, DtBomew.Rows[i]["MaterialCode"].ToString(), TxtJobcardNo.Text, TxtLocationCode.Text);
                                    }
                                    else
                                    {
                                        DtBomHS = BL.SelectProdRequest("WarehouseStock", txtSCCode.Text, DtBomew.Rows[i]["MaterialCode"].ToString(), TxtJobcardNo.Text, TxtLocationCode.Text);


                                    }

                                    if (DtBomHS.Rows.Count > 0)
                                    {
                                        GridBomMaterial.Rows[i].Cells[4].Value = DtBomHS.Rows[0]["Qty"].ToString();
                                    }
                                    else
                                    {//GridBomMaterial.Rows[i].Cells[3].Value = DtBom.Rows[i]["NeedQty"].ToString();
                                        GridBomMaterial.Rows[i].Cells[4].Value = "0.00";
                                    }
                                    double bomQty = 0.00, NeedQty = 0.00, Qty = 0.00;

                                    bomQty = Convert.ToDouble(GridBomMaterial.Rows[i].Cells[2].Value);
                                    Qty = Convert.ToDouble(txtPrdReqQty.Text);
                                    NeedQty = bomQty * Qty;
                                    GridBomMaterial.Rows[i].Cells[3].Value = NeedQty.ToString();


                                }

                            }
                        }
                        else
                        {
                            DtBomew = BL.SelectProdRequest("FillBom", TxtItemCode.Text, txtPrdReqQty.Text, "", TxtLocationCode.Text);
                            if (DtBomew.Rows.Count > 0)
                            {
                                GridBomMaterial.Rows.Clear();
                                for (int i = 0; i < DtBomew.Rows.Count; i++)
                                {
                                    GridBomMaterial.Rows.Add();
                                    GridBomMaterial.Rows[i].Cells[0].Value = DtBomew.Rows[i]["MaterialCode"].ToString();
                                    GridBomMaterial.Rows[i].Cells[1].Value = DtBomew.Rows[i]["MaterialName"].ToString();
                                    GridBomMaterial.Rows[i].Cells[2].Value = DtBomew.Rows[i]["Quantity"].ToString();
                                    if (CmpAssembly.Text == "Bom Assembly")
                                    {
                                        DtBomHS = BL.SelectProdRequest("WarehouseStockAssembl", txtSCCode.Text, DtBomew.Rows[i]["MaterialCode"].ToString(), TxtJobcardNo.Text, TxtLocationCode.Text);
                                    }
                                    else
                                    {
                                        DtBomHS = BL.SelectProdRequest("WarehouseStock", txtSCCode.Text, DtBomew.Rows[i]["MaterialCode"].ToString(), TxtJobcardNo.Text, TxtLocationCode.Text);


                                    }

                                    if (DtBomHS.Rows.Count > 0)
                                    {
                                        GridBomMaterial.Rows[i].Cells[4].Value = DtBomHS.Rows[0]["Qty"].ToString();
                                    }
                                    else
                                    {//GridBomMaterial.Rows[i].Cells[3].Value = DtBom.Rows[i]["NeedQty"].ToString();
                                        GridBomMaterial.Rows[i].Cells[4].Value = "0.00";
                                    }
                                    double bomQty = 0.00, NeedQty = 0.00, Qty = 0.00;

                                    bomQty = Convert.ToDouble(GridBomMaterial.Rows[i].Cells[2].Value);
                                    Qty = Convert.ToDouble(txtPrdReqQty.Text);
                                    NeedQty = bomQty * Qty;
                                    GridBomMaterial.Rows[i].Cells[3].Value = NeedQty.ToString();


                                }

                            }
                        }
                        break;


                    case "Sheet":
                        int RowCount1 = GridSheet.RowCount;
                      if ((GridSheet.CurrentCell.RowIndex + 1) == RowCount1)
                        {
                            if (SW.SWGridCheckReapted(GridSheet, FrmView.listvar, 0))
                            {

                                RowCount1 = GridSheet.RowCount;
                                GridSheet.Rows.Add();
                                GridSheet.Rows[RowCount1 - 1].Cells[0].Value = FrmView.listvar;
                                GridSheet.Rows[RowCount1 - 1].Cells[1].Value = FrmView.ListSubVar;
                                GridSheet.Rows[RowCount1 - 1].Cells[4].Value = FrmView.ListSubVar1;
                                GridSheet.Rows[RowCount1 - 1].Cells[5].Value = SW.SWGet_Name("PurchaseUom", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                                GridSheet.Rows[RowCount1 - 1].Cells[6].Value = FrmView.ListSubVar2;
                                GridSheet.Rows[RowCount1 - 1].Cells[7].Value = FrmView.ListSubVar3;
                                GridSheet.Rows[RowCount1 - 1].Cells[8].Value = FrmView.ListSubVar4;
                                GridSheet.Rows[RowCount1 - 1].Cells[9].Value = SW.SWGet_Name("WeightQty", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                                GridSheet.Rows[RowCount1 - 1].Cells[10].Value = SW.SWGet_Name("Density", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                                double weight = Convert.ToDouble(SW.SWGet_Name("WeightQty", "Tbl_ItemHd", "ItemCode", GridBomMaterial.Rows[0].Cells[0].Value.ToString()));
                                GridSheet.Rows[RowCount1 - 1].Cells[3].Value = ((weight * Convert.ToDouble(txtPrdReqQty.Text)) / Convert.ToDouble(SW.SWGet_Name("WeightQty", "Tbl_ItemHd", "ItemCode", FrmView.listvar)));
                             
                                GridSheet.Rows[RowCount1 - 1].Cells[3].Selected = true;
                                GridSheet.CurrentCell = GridSheet.Rows[RowCount1 - 1].Cells[3];
                            }
                            else
                            {
                                MessageBox.Show("Item Code Already Exist", SW.strCompanyName);
                            }
                        }
                        else
                        {
                           
                            if (SW.SWGridCheckReapted(GridSheet, FrmView.listvar, 0))
                            {

                                RowCount = GridSheet.RowCount;
                                GridSheet.CurrentRow.Cells[0].Value = FrmView.listvar;
                                GridSheet.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                                GridSheet.CurrentRow.Cells[4].Value = FrmView.ListSubVar1;
                                GridSheet.CurrentRow.Cells[5].Value = SW.SWGet_Name("PurchaseUom", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                                GridSheet.CurrentRow.Cells[6].Value = FrmView.ListSubVar2;
                                GridSheet.CurrentRow.Cells[7].Value = FrmView.ListSubVar3;
                                GridSheet.CurrentRow.Cells[8].Value = FrmView.ListSubVar4;
                                GridSheet.CurrentRow.Cells[9].Value = SW.SWGet_Name("WeightQty", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                                GridSheet.CurrentRow.Cells[10].Value = SW.SWGet_Name("Density", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                                double weight = Convert.ToDouble(SW.SWGet_Name("WeightQty", "Tbl_ItemHd", "ItemCode", GridBomMaterial.Rows[0].Cells[0].Value.ToString()));
                                GridSheet.CurrentRow.Cells[3].Value = ((weight * Convert.ToDouble(txtPrdReqQty.Text)) / Convert.ToDouble(SW.SWGet_Name("WeightQty", "Tbl_ItemHd", "ItemCode", FrmView.listvar)));
                              
                                GridSheet.CurrentRow.Cells[3].Selected = true;
                                GridSheet.CurrentCell = GridSheet.CurrentRow.Cells[3];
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdRequest");
                    FrmV.Show(this);
                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdRequest");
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

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdRequest");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
               
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtSCCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbItemType.Text != "")
                {
                    Callsearch("SubCont");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdRequest");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtSCCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbItemType.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("SubCont");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdRequest");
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

        private void txtSCCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbItemType.Text != "")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SubCont");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdRequest");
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

        private void txtPrdSchNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbItemType.Text == "FG")
                {
                    Callsearch("JobOrder");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProdRequest");
                    FrmV.Show(this);
                }
                if (CmbItemType.Text == "Npd")
                {
                    Callsearch("JobOrder");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdRequest");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtPrdSchNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbItemType.Text == "FG")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("JobOrder");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProdRequest");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                if (CmbItemType.Text == "Npd")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("JobOrder");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdRequest");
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

        private void txtPrdSchNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbItemType.Text == "FG")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("JobOrder");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProdRequest");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }

                if (CmbItemType.Text == "Npd")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("JobOrder");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdRequest");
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

        private void txtOpCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbItemType.Text != "")
                {
                    Callsearch("Operation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdRequest");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtOpCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbItemType.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Operation");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdRequest");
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

        private void txtOpCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbItemType.Text != "")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Operation");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdRequest");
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

        private void BtnSubmit_Click(object sender, EventArgs e)
        {

            if (BtnSubmit.Text == "&Submit")
            {
                StrAction = "Save";
            }
            else
            {
                StrAction = "Update";
                if (BtnSubmit.Text == "&Update")
                {
                    if (SW.ChkReverseData("This Production Request No", "Tbl_ProductionGrnHd", "ProductionRequestNo", TxtLocationCode.Text + txtPrdReqNo.Text + "/" + txtAccYear.Text, "", "", "for Production GRN") == false)
                    {
                        return;
                    }
                }
            }
            if (SW.ValidateForm(this))
            {
                if (TxtCut.Text != "0")
                {
                    if (SW.SWGridValidate(GridBomMaterial))
                    {
                        if (SW.SWGridValidate(GridReturnItem))
                        {
                            //if (SW.SWGridValidate(GridSheet))
                            //{
                                //if (SW.SWGridValidate(GrdIssueItem))
                                //{
                                    //if (ChkInnerGridQty(DtData5) == false)
                                    //{
                                    //    return;
                                    //}
                            //if (SW.ChkReverseData("This Jobcard", "Tbl_productionReqHd ", "JobCardNo", TxtJobcardNo.Text, "", "", "Already saved"))
                            //{
                                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        ChangeRecord(StrAction);

                                    }
                            //}
                                //}
                           // }
                        }
                    }
                }
                else
                {
                    if (SW.SWGridValidate(GridBomMaterial))
                    {
                        if (SW.SWGridValidate(GridReturnItem))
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
        private void InsertTable(string FlagType)
        {
            if (StrAction == "Save")
            {
                CodeGen();
            }
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
             DtData1 = new DataTable();
            DataTable DtAllocate1 = new DataTable();
            DataRow DRow1 = null;

            DataTable DtData2 = new DataTable();
            DataTable DtAllocate2 = new DataTable();
            DataRow DRow2 = null;
            string com = TxtLocationCode.Text + txtPrdReqNo.Text + "/" + txtAccYear.Text;
            DataRow DRow = null;
          

            DtData.Columns.Add(new DataColumn("ProdRequestNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("BomQuatity", typeof(string)));
            DtData.Columns.Add(new DataColumn("NeedQuatity", typeof(string)));
            DtData.Columns.Add(new DataColumn("StockQuatity", typeof(string)));
            DtData.Columns.Add(new DataColumn("FromStock", typeof(string)));
            DtData.Columns.Add(new DataColumn("CuttingPlan", typeof(string)));           
            DtData.Columns.Add(new DataColumn("SlNo", typeof(int)));


            DtData1.Columns.Add(new DataColumn("ProdRequestNo", typeof(string)));
            DtData1.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Quatity", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Uom", typeof(string)));
            DtData1.Columns.Add(new DataColumn("PurchaseUom", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Length", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Width", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Thickness", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Weightkgs", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Density", typeof(string)));
            DtData1.Columns.Add(new DataColumn("SlNo", typeof(int)));

                      
            DtData2.Columns.Add(new DataColumn("ProdRequestNo", typeof(string)));
            DtData2.Columns.Add(new DataColumn("Type", typeof(string)));          
            DtData2.Columns.Add(new DataColumn("RetItemCode", typeof(string)));
            DtData2.Columns.Add(new DataColumn("RetItemQuatity", typeof(string)));
            DtData2.Columns.Add(new DataColumn("SlNo", typeof(int)));
            
            for (int i = 0; i < GridBomMaterial.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["ProdRequestNo"] = Convert.ToString(com);
                DRow["ItemCode"] = Convert.ToString(GridBomMaterial.Rows[i].Cells[0].Value);
                DRow["BomQuatity"] = Convert.ToString(GridBomMaterial.Rows[i].Cells[2].Value);
                DRow["NeedQuatity"] = Convert.ToString(GridBomMaterial.Rows[i].Cells[3].Value);
                DRow["StockQuatity"] = Convert.ToString(GridBomMaterial.Rows[i].Cells[4].Value);
                DRow["FromStock"] = Convert.ToString(GridBomMaterial.Rows[i].Cells[5].Value);
                DRow["CuttingPlan"] = Convert.ToString(GridBomMaterial.Rows[i].Cells[6].Value);
                DRow["SlNo"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }


            for (int i = 0; i < GridSheet.Rows.Count - 1; i++)
            {
                DRow1 = DtData1.NewRow();
                DRow1["ProdRequestNo"] = Convert.ToString(com);
                DRow1["ItemCode"] = Convert.ToString(GridSheet.Rows[i].Cells[0].Value);
                DRow1["Quatity"] = Convert.ToString(GridSheet.Rows[i].Cells[3].Value);
                DRow1["Uom"] = Convert.ToString(GridSheet.Rows[i].Cells[4].Value);
                DRow1["PurchaseUom"] = Convert.ToString(GridSheet.Rows[i].Cells[5].Value);
                DRow1["Length"] = Convert.ToString(GridSheet.Rows[i].Cells[6].Value);
                DRow1["Width"] = Convert.ToString(GridSheet.Rows[i].Cells[7].Value);
                DRow1["Thickness"] = Convert.ToString(GridSheet.Rows[i].Cells[8].Value);
                DRow1["Weightkgs"] = Convert.ToString(GridSheet.Rows[i].Cells[9].Value);
                DRow1["Density"] = Convert.ToString(GridSheet.Rows[i].Cells[10].Value);
                DRow1["SlNo"] = Convert.ToInt32(i + 1);
                DtData1.Rows.Add(DRow1);
                DtAllocate1 = DtData1;
            }

            for (int i = 0; i < GridReturnItem.Rows.Count - 1; i++)
            {
                DRow2 = DtData2.NewRow();
                DRow2["ProdRequestNo"] = Convert.ToString(com);
                DRow2["Type"] = Convert.ToString(GridReturnItem.Rows[i].Cells[0].Value);
                DRow2["RetItemCode"] = Convert.ToString(GridReturnItem.Rows[i].Cells[1].Value);
                DRow2["RetItemQuatity"] = Convert.ToString(GridReturnItem.Rows[i].Cells[3].Value);
                DRow2["SlNo"] = Convert.ToInt32(i + 1);
                DtData2.Rows.Add(DRow2);
                DtAllocate2 = DtData2;
            }

            DtAllocate5 = DtData5;
            DtAllocate6 = DtData6;
            string assembly;
            //if (ChkAssembly.Checked == true)
            //{
            //    assembly = "1";
            //}
            //else
            //{
            //    assembly = "0";
            //}


            DtInsert = BL.InsertProdRequest(TxtLocationCode.Text, com, txtPrdReqDate.Text, CmbItemType.Text, txtAccYear.Text, txtSCCode.Text, txtPrdSchNo.Text, txtPrdSchDate.Text,
            TxtItemCode.Text, txtRetItemCode.Text, txtOpCode.Text,txtPrdReqQty.Text,Convert.ToString(_intIncNo), SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),
            FlagType, DtAllocate, DtAllocate1, DtAllocate2, DtAllocate5, DtAllocate6, TxtPoNo.Text,
            TxtJobcardNo.Text, TxtSchQty.Text, TxtPendingQty.Text, CmpAssembly.Text, textBox1.Text);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {

                MessageBox.Show("Production Request No" + " " + com + " " + "" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
               
                SW.SWCntrlsClear(this);
                DtData1.Rows.Clear();
                DtData5.Rows.Clear();
                DtData6.Rows.Clear();
                DtData2.Rows.Clear();
                GrdIssueItem.Rows.Clear();
                GridBomMaterial.Rows.Clear();
                GridSheet.Rows.Clear();
                GridReturnItem.Rows.Clear();
                SW.SetFunctionalrights("Stores", "Production Request");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtLocationCode.Focus();
                FillGrid();             
            
                
              
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }
        private void CodeGen()
        {
            if (TxtLocationCode.Text != "")
            {
                _intIncNo = SW.SWGetMaxCode("Tbl_productionReqHd", "incno", "Locationcode", "Accyear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);                
                txtPrdReqNo.Text ="PRJ" +Convert.ToString(string.Format("{0:D5}", _intIncNo));
                txtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());

                txtPrdReqDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
            }
        }

        private void GrdIssueItem_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdIssueItem.CurrentCell.ColumnIndex == 0)
            {
                Callsearch("InnerItem");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdRequest");
                FrmV.ShowDialog(this);
            }
        }

        private void GrdIssueItem_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode;
            if (GrdIssueItem.CurrentCell.ColumnIndex == 0)
            {

                keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("InnerItem");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdRequest");
                    FrmV.ShowDialog(this);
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
                    String JobCardNo, PartCode;
                    PartCode = Convert.ToString(GridSheet.CurrentRow.Cells[0].Value);
                    SW.STRowDelete(GrdIssueItem);
                    InnerDataDelF25(DtData5, "", PartCode);
                    InnerDataDelF26(DtData6, "", PartCode);
                }
            }
            SW.SWRowHeaderNo(GrdIssueItem);
        }

        private void GrdIssueItem_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (GrdIssueItem.CurrentCell.ColumnIndex == 0)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("InnerItem");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdRequest");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
        }
        private void InnerDataDelF25(DataTable DT1, String JobCardNo, String PartCode)
        {
            try
            {
                String VntIssueNo = Convert.ToString(TxtLocationCode.Text + txtPrdReqNo.Text + "/" + txtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData5.Rows[j - 1][0].ToString() == VntIssueNo) && (DtData5.Rows[j - 1][1].ToString() == PartCode))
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
        private void InnerDataDelF26(DataTable DT1, String JobCardNo, String PartCode)
        {
            try
            {
                String VntIssueNo = Convert.ToString(TxtLocationCode.Text + txtPrdReqNo.Text + "/" + txtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData6.Rows[j - 1][0].ToString() == VntIssueNo) && (DtData6.Rows[j - 1][1].ToString() == PartCode))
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

        private void GridSheet_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            if (GridSheet.CurrentCell.ColumnIndex == 0)
            {
                Callsearch("Sheet");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdRequest");
                FrmV.ShowDialog(this);
            }
        }

        private void GridSheet_KeyDown(object sender, KeyEventArgs e)
        {
            if (GridSheet.CurrentCell.ColumnIndex == 0)
            {
                int keyCode;
                keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Sheet");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdRequest");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            }
            if (e.KeyCode == Keys.F2)
            {
                if (GridSheet.RowCount > 1)
                {
                    SW.STRowDelete(GridSheet);
                }
            }
            if (e.KeyCode == Keys.F3)
            {
                DataGridViewRow DataGrid = new DataGridViewRow();
                GridSheet.Rows.Insert(GridSheet.CurrentRow.Index, DataGrid);
            }
            SW.SWRowHeaderNo(GridSheet);
        }

        private void GridSheet_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (GridSheet.CurrentCell.ColumnIndex == 0)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Sheet");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdRequest");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }

        }

        private void TxtScrapCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("ScrapCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdRequest");
                FrmV.Show(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void TxtScrapCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("ScrapCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdRequest");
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

        private void TxtScrapCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("ScrapCode");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdRequest");
            FrmV.Show(this);
        }

        private void TxtScrapWeight_KeyPress(object sender, KeyPressEventArgs e)
        {
              SW.FlexAllowNumeric(TxtDeviation, e);
        
            
        }

        private void TxtDeviation_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumeric(TxtDeviation, e);
        }

        private void TxtDeviation_Validated(object sender, EventArgs e)
        {
            if (TxtDeviation.Text == "" || TxtDeviation.Text == "." || TxtDeviation.Text == "0.")
            {
                TxtDeviation.Text = "0.00";
            }
            WeightTotal();
        }

        private void TxtScrapWeight_Validated(object sender, EventArgs e)
        {
            if (TxtScrapWeight.Text == "" || TxtScrapWeight.Text == "." || TxtScrapWeight.Text == "0.")
            {
                TxtScrapWeight.Text = "0.00";
            }
            Txtscrap.Text = TxtScrapWeight.Text;
            WeightTotal();
        }

        private void GridReturnItem_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            if (Convert.ToString(GridReturnItem.CurrentRow.Cells[0].Value) != "")
            {
                if (GridReturnItem.CurrentCell.ColumnIndex == 1)
                {
                    Callsearch("RetItem");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdRequest");
                    FrmV.ShowDialog(this);
                }
            }
            else
            {
                MessageBox.Show("Choose the Type");
            }
        }

        private void GridReturnItem_KeyDown(object sender, KeyEventArgs e)
        {
            if (GridReturnItem.CurrentCell.ColumnIndex == 1)
            {
                int keyCode;
                keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("RetItem");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdRequest");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            }
            if (e.KeyCode == Keys.F2)
            {
                if (GridReturnItem.RowCount > 1)
                {
                    SW.STRowDelete(GridReturnItem);
                }
            }
            if (e.KeyCode == Keys.F3)
            {
                DataGridViewRow DataGrid = new DataGridViewRow();
                GridReturnItem.Rows.Insert(GridReturnItem.CurrentRow.Index, DataGrid);
            }
            SW.SWRowHeaderNo(GridReturnItem);
        }

        private void GridReturnItem_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (GridReturnItem.CurrentCell.ColumnIndex == 1)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("RetItem");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdRequest");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
        }

        private void GrdFillGrid_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            if (Convert.ToString(GrdFillGrid.CurrentRow.Cells[0].Value) != "" || Convert.ToString(GrdFillGrid.CurrentRow.Cells[0].Value) != null)
            {

                if (GrdFillGrid.CurrentCell.ColumnIndex == 5)
                {
                    SW.SetFunctionalrights("Stores", "Production Request");
                    StrAction = "Update";
                    BtnSubmit.Text = "&Update";

                    string sp = Convert.ToString(GrdFillGrid.CurrentRow.Cells[0].Value);
                    string[] sps;
                    sps = sp.Split("/".ToCharArray());

                    txtPrdReqNo.Text = sps[0].Substring(sps[0].Length - 8, 8);
                    txtPrdReqNo.Text = sps[0];
                    txtAccYear.Text = sps[1];
                    DisplayHeaderTable(Convert.ToString(GrdFillGrid.CurrentRow.Cells[0].Value));
                    DisplayBomTable(Convert.ToString(GrdFillGrid.CurrentRow.Cells[0].Value));
                    DisplayReturnTable(Convert.ToString(GrdFillGrid.CurrentRow.Cells[0].Value));
                    DisplaySheetTable(Convert.ToString(GrdFillGrid.CurrentRow.Cells[0].Value));
                    DisplayInnerTable(Convert.ToString(GrdFillGrid.CurrentRow.Cells[0].Value));
                    TbSubDc.SelectedTab = Add;
                    SW.SWFormButtonStatus(this, "Update");
                    BtnSubmit.Enabled = true;
                    TxtSchQty.Enabled = false;
                    //txtPrdReqQty.Enabled = false;
                    //TbSCGRN.Focus();

                }
                else if (GrdFillGrid.CurrentCell.ColumnIndex == 6)
                {
                    StrAction = "Delete";
                    SW.SetFunctionalrights("Stores", "Production Request");
                    if (MdlAuto.StrDelete == "0")
                    {
                        MessageBox.Show("Delete Not Allowed", SW.strCompanyName);
                        return;
                    }

                    if (SW.ChkReverseData("This Production Request No", "Tbl_ProductionGrnHd", "ProductionRequestNo", Convert.ToString(GrdFillGrid.CurrentRow.Cells[0].Value), "", "", "for Production GRN"))
                            {
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectProdRequest("Delete", Convert.ToString(GrdFillGrid.CurrentRow.Cells[0].Value), "", "", TxtLocationCode.Text); 
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            FillGrid();
                           // TxtGrnTime.Text = DateTime.Now.ToString("hh:mm tt");
                        }

                    }
                }

            }
        }
        public void DisplayHeaderTable(String ProdReqNo)
        {
            try
            {
                DataSet DS = new DataSet();
                string po = Convert.ToString(GrdFillGrid.CurrentRow.Cells[0].Value);
                DS = BL.SelectProdRequestDS("SelectHD", ProdReqNo,"","","");
                if (DS.Tables[0].Rows.Count > 0)
                {
                    string[] no = po.Split('/');
                    CmbItemType.Text = DS.Tables[0].Rows[0]["ItemType"].ToString();
                    TxtLocationCode.Text = DS.Tables[0].Rows[0]["Locationcode"].ToString();
                    TxtLocationName.Text =SW.SWGet_Name("LocationName", "Tbl_Location", "Locationcode", DS.Tables[0].Rows[0]["Locationcode"].ToString());
                    txtPrdReqNo.Text = no[0].ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length));
                    TxtPoNo.Text = DS.Tables[0].Rows[0]["PoNo"].ToString();
                    TxtPoDate.Text = Convert.ToDateTime(SW.SWGet_Name("PODt", "Tbl_SCPOHd", "PONo", DS.Tables[0].Rows[0]["PoNo"].ToString())).ToString("dd/MM/yyyy");
                    txtAccYear.Text = DS.Tables[0].Rows[0]["AccYear"].ToString();
                    if (Convert.ToString(DS.Tables[0].Rows[0]["ProdRequestDate"]) == "")
                    {
                        txtPrdReqDate.Text = "";
                    }
                    else
                    {
                        txtPrdReqDate.Text = (Convert.ToDateTime(DS.Tables[0].Rows[0]["ProdRequestDate"]).ToString("dd/MM/yyyy"));
                    }
                    txtPrdSchNo.Text = DS.Tables[0].Rows[0]["ProdSchNo"].ToString();
                    if (Convert.ToString(DS.Tables[0].Rows[0]["ProdSchDate"]) == "" || (Convert.ToDateTime(DS.Tables[0].Rows[0]["ProdSchDate"]).ToString("dd/MM/yyyy"))== "01/01/1900")
                    {
                        txtPrdSchDate.Text = "";
                    }
                    else
                    {
                        txtPrdSchDate.Text = (Convert.ToDateTime(DS.Tables[0].Rows[0]["ProdSchDate"]).ToString("dd/MM/yyyy"));
                    }
                    txtSCCode.Text = DS.Tables[0].Rows[0]["SubContCode"].ToString();
                    txtScName.Text = SW.SWGet_Name("PartyName", "Tbl_VendorHd", "PartyCode", DS.Tables[0].Rows[0]["SubContCode"].ToString());
                    txtOpCode.Text = DS.Tables[0].Rows[0]["OperationCode"].ToString();
                    txtOpName.Text = SW.SWGet_Name("OperationName", "Tbl_Operation", "OperationCode", DS.Tables[0].Rows[0]["OperationCode"].ToString());
                    txtRetItemCode.Text = DS.Tables[0].Rows[0]["ReturnItemCode"].ToString();
                    txtPrdReqQty.Text = DS.Tables[0].Rows[0]["ProdReqQuatity"].ToString();
                    TxtItemCode.Text = DS.Tables[0].Rows[0]["Itemcode"].ToString();
                    TxtItemName.Text = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DS.Tables[0].Rows[0]["Itemcode"].ToString());
                    TxtJobcardNo.Text = DS.Tables[0].Rows[0]["JobCardNo"].ToString();
                    TxtSchQty.Text = DS.Tables[0].Rows[0]["JobCardQty"].ToString();
                    TxtPendingQty.Text = DS.Tables[0].Rows[0]["PendingQty"].ToString();
                    CmpAssembly.Text = DS.Tables[0].Rows[0]["Chkassembly"].ToString();
                    textBox1.Text = DS.Tables[0].Rows[0]["dcno"].ToString();

                    //if (Convert.ToString(DS.Tables[0].Rows[0]["Chkassembly"].ToString()) == "1")
                    //{
                    //    ChkAssembly.Checked = true;
                    //}
                    //else
                    //{
                    //    ChkAssembly.Checked = false;
                    //}
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayBomTable(String ProdReqNo)
        {
            try
            {
                GridBomMaterial.Rows.Clear();
                DataSet DS = new DataSet();
                DS = BL.SelectProdRequestDS("SelectBomDt", ProdReqNo, "","","");
                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        GridBomMaterial.Rows.Add();
                        GridBomMaterial.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["ItemCode"].ToString();
                        GridBomMaterial.Rows[i].Cells[1].Value = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DS.Tables[0].Rows[0]["ItemCode"].ToString());
                        GridBomMaterial.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["BomQuatity"].ToString();
                        GridBomMaterial.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["NeedQuatity"].ToString();
                        GridBomMaterial.Rows[i].Cells[4].Value = DS.Tables[0].Rows[i]["StockQuatity"].ToString();
                        GridBomMaterial.Rows[i].Cells[5].Value = DS.Tables[0].Rows[i]["FromStock"].ToString();
                        GridBomMaterial.Rows[i].Cells[6].Value = DS.Tables[0].Rows[i]["CuttingPlan"].ToString();
                      
                    }
                }
              
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplaySheetTable(String ProdReqNo)
        {
            try
            {
                GridSheet.Rows.Clear();
                DataSet DS = new DataSet();
                DS = BL.SelectProdRequestDS("SelectSheetDt", ProdReqNo, "","","");
                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        GridSheet.Rows.Add();
                        GridSheet.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["ItemCode"].ToString();
                        GridSheet.Rows[i].Cells[1].Value = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DS.Tables[0].Rows[i]["ItemCode"].ToString());
                        GridSheet.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["Quatity"].ToString();
                        GridSheet.Rows[i].Cells[4].Value = DS.Tables[0].Rows[i]["Uom"].ToString();
                        GridSheet.Rows[i].Cells[5].Value = DS.Tables[0].Rows[i]["PurchaseUom"].ToString();
                        GridSheet.Rows[i].Cells[6].Value = DS.Tables[0].Rows[i]["Length"].ToString();
                        GridSheet.Rows[i].Cells[7].Value = DS.Tables[0].Rows[i]["Width"].ToString();
                        GridSheet.Rows[i].Cells[8].Value = DS.Tables[0].Rows[i]["Thickness"].ToString();
                        GridSheet.Rows[i].Cells[9].Value = DS.Tables[0].Rows[i]["Weightkgs"].ToString();
                        GridSheet.Rows[i].Cells[10].Value = DS.Tables[0].Rows[i]["Density"].ToString();

                    }
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayReturnTable(String ProdReqNo)
        {
            try
            {
                GridReturnItem.Rows.Clear();
                DataSet DS = new DataSet();
                DS = BL.SelectProdRequestDS("SelectReturnDt", ProdReqNo, "","","");
                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    
                    for (int i = 0; i < row; i++)
                    {
                        GridReturnItem.Rows.Add();
                        GridReturnItem.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["Type"].ToString();
                        GridReturnItem.Rows[i].Cells[1].Value = DS.Tables[0].Rows[i]["RetItemCode"].ToString();
                        GridReturnItem.Rows[i].Cells[2].Value = SW.SWGet_Name("ItemName", "viwitemAllDetails", "ItemCode", DS.Tables[0].Rows[i]["RetItemCode"].ToString());
                        GridReturnItem.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["RetItemQuatity"].ToString();
                        

                    }
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DisplayInnerTable(String ProdReqNo)
        {
            DtData5.Rows.Clear();
            DtData6.Rows.Clear();
            DataSet DS = new DataSet();
            DS = BL.SelectProdRequestDS("SelectCuttingDt", ProdReqNo, "","","");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                DataRow DRow5 = null;
                for (int i = 0; i < DS.Tables[0].Rows.Count; i++)
                {
                    DRow5 = DtData5.NewRow();

                    DRow5["ProdRequestNo"] = DS.Tables[0].Rows[i]["ProdRequestNo"].ToString();
                    DRow5["ItemCode"] = DS.Tables[0].Rows[i]["ItemCode"].ToString();
                    DRow5["ReceivedQty"] = DS.Tables[0].Rows[i]["ReceivedQty"].ToString();
                    DRow5["MaterialCode"] = DS.Tables[0].Rows[i]["MaterialCode"].ToString();
                    DRow5["MaterialName"] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DS.Tables[0].Rows[i]["MaterialCode"].ToString());
                    DRow5["UOM"] = SW.SWGet_Name("Uom", "Tbl_ItemHd", "ItemCode", DS.Tables[0].Rows[i]["MaterialCode"].ToString());
                    DRow5["Qty"] = DS.Tables[0].Rows[i]["Qty"].ToString();
                    DRow5["Length"] = DS.Tables[0].Rows[i]["Length"].ToString();
                    DRow5["Width"] = DS.Tables[0].Rows[i]["Width"].ToString();
                    DRow5["Thickness"] = DS.Tables[0].Rows[i]["Thickness"].ToString();
                    DRow5["Weight"] = DS.Tables[0].Rows[i]["Weight"].ToString();
                    DRow5["StockType"] = DS.Tables[0].Rows[i]["StockType"].ToString();
                    DRow5["RowNo"] = DS.Tables[0].Rows[i]["RowNo"].ToString();
                    DRow5["SlNo"] = DS.Tables[0].Rows[i]["SlNo"].ToString();

                    DtData5.Rows.Add(DRow5);
                }

            }

            DS = BL.SelectProdRequestDS("SelectScrapDt", ProdReqNo, "","","");
            row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                DataRow DRow6 = null;
                for (int i = 0; i < DS.Tables[0].Rows.Count; i++)
                {
                    DRow6 = DtData6.NewRow();

                    DRow6["ProdRequestNo"] = DS.Tables[0].Rows[i]["ProdRequestNo"].ToString();
                    DRow6["ItemCode"] = DS.Tables[0].Rows[i]["ItemCode"].ToString();
                    DRow6["ScrapItemCode"] = DS.Tables[0].Rows[i]["ScrapItemCode"].ToString();
                    DRow6["ScrapWeight"] = DS.Tables[0].Rows[i]["ScrapWeight"].ToString();
                    DRow6["Deviation"] = DS.Tables[0].Rows[i]["Deviation"].ToString();
                    DRow6["ComponentWeight"] = DS.Tables[0].Rows[i]["ComponentWeight"].ToString();
                    DRow6["CutBitWeight"] = DS.Tables[0].Rows[i]["CutBitWeight"].ToString();
                    DRow6["ScrapPer"] = DS.Tables[0].Rows[i]["ScrapPer"].ToString();
                    DRow6["TotalWeight"] = DS.Tables[0].Rows[i]["TotalWeight"].ToString();
                    DRow6["PType"] = DS.Tables[0].Rows[i]["PType"].ToString();
                    DtData6.Rows.Add(DRow6);
                }

            }
        }
        private void FillGrid()
        {
            //GrdFillGrid.Rows.Clear();
            DataSet DS = new DataSet();
            DS = BL.SelectProdRequestDS("FillGrid", "", "","","");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                GrdFillGrid.AutoGenerateColumns = false;
                GrdFillGrid.DataSource = DS.Tables[0];
                SW.SWRowHeaderNo(GrdFillGrid);
            }
            else
            {
                GrdFillGrid.AutoGenerateColumns = false;
                GrdFillGrid.DataSource = DS.Tables[0];
                GrdFillGrid.Refresh();
            }
                //for (int i = 0; i < row; i++)
                //{
                //    GrdFillGrid.Rows.Add();
                //    GrdFillGrid.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["ProdRequestNo"].ToString();
                //    GrdFillGrid.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["ProdRequestDate"]).ToString("dd/MM/yyyy");
                //    GrdFillGrid.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["ItemType"].ToString();
                //    GrdFillGrid.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["ProdSchNo"].ToString();
                //    GrdFillGrid.Rows[i].Cells[4].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["ProdSchDate"]).ToString("dd/MM/yyyy");
                //}
               
            
        }



        private void FillGrid1()
        {
            //GrdFillGrid.Rows.Clear();
            DataSet DS = new DataSet();
            DS = BL.SelectProdRequestDS("ShowAll", "", "","","");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                GrdFillGrid.AutoGenerateColumns = false;
                GrdFillGrid.DataSource = DS.Tables[0];
                SW.SWRowHeaderNo(GrdFillGrid);
            }
            else
            {
                GrdFillGrid.AutoGenerateColumns = false;
                GrdFillGrid.DataSource = DS.Tables[0];
                GrdFillGrid.Refresh();
            }
        }
        private void TbSubDc_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbSubDc.SelectedTab.Text == "Edit")
                {
                    DtData5.Rows.Clear();
                    DtData6.Rows.Clear();
                    GrdIssueItem.Rows.Clear();
                    GridBomMaterial.Rows.Clear();
                    GridSheet.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    CodeGen();
                    //CmbGrnType.Text = "General";
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        DtData5.Rows.Clear();
                        DtData6.Rows.Clear();
                        GrdIssueItem.Rows.Clear();
                        GridBomMaterial.Rows.Clear();
                        GridSheet.Rows.Clear();
                        GridReturnItem.Rows.Clear();                      
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                      //  CmbGrnType.Text = "General";
                        FillGrid();
                        SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                        CodeGen();
                        //TxtGrnTime.Text = DateTime.Now.ToString("hh:mm tt");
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
            DtData5.Rows.Clear();
            DtData6.Rows.Clear();
            SW.SWCntrlsClear(this);
            GrdIssueItem.Rows.Clear();
            GridBomMaterial.Rows.Clear();
            GridSheet.Rows.Clear();
            GridReturnItem.Rows.Clear();
        }

        private void txtPrdReqQty_TextChanged(object sender, EventArgs e)
        {
            if(txtPrdReqQty.Text!="")
            {
                if( GridBomMaterial.Rows.Count>1)
                {
                    double bomQty=0.00,NeedQty=0.00,Qty=0.00;
                    for (int i = 0; i < GridBomMaterial.Rows.Count - 1; i++)
                    {
                       bomQty= Convert.ToDouble(GridBomMaterial.Rows[i].Cells[2].Value);
                       Qty = Convert.ToDouble(txtPrdReqQty.Text);
                       NeedQty = bomQty * Qty;
                       GridBomMaterial.Rows[i].Cells[3].Value = NeedQty.ToString();
                    }
                }
                //if (TxtPendingQty.Text != "")
                //{
                //    TxtPendingQty.Text = Convert.ToString(Convert.ToDouble(TxtPendingQty.Text) - Convert.ToDouble(txtPrdReqQty.Text));
                //}
                
            }
        }

        private void GridBomMaterial_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GridBomMaterial);
        }

        private void GridBomMaterial_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GridBomMaterial);
        }

        private void GridSheet_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GridSheet);
        }

        private void GridSheet_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GridSheet);
        }

        private void GridReturnItem_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GridReturnItem);
        }

        private void GridReturnItem_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GridReturnItem);
        }

        private void GrdIssueItem_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdIssueItem);
        }

        private void GrdIssueItem_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdIssueItem);
        }

        private void TxtPoNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("PoNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdRequest");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPoNo_KeyDown(object sender, KeyEventArgs e)
        {

            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("PoNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdRequest");
                FrmV.Show(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtPoNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("PoNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdRequest");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void TxtItemCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbItemType.Text == "Loose" || CmbItemType.Text == "Sub Assembly")
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdRequest");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (CmbItemType.Text == "Loose" || CmbItemType.Text == "Sub Assembly")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdRequest");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
        }

        private void TxtItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (CmbItemType.Text == "Loose" || CmbItemType.Text == "Sub Assembly")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdRequest");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
        }

        private void GridBomMaterial_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (GridBomMaterial.RowCount > 1)
                {
                    SW.STRowDelete(GridBomMaterial);
                }
            }
            if (e.KeyCode == Keys.F3)
            {
                DataGridViewRow DataGrid = new DataGridViewRow();
                GridBomMaterial.Rows.Insert(GridBomMaterial.CurrentRow.Index, DataGrid);
            }
            SW.SWRowHeaderNo(GridBomMaterial);
        }

        private void GridBomMaterial_KeyPress(object sender, KeyPressEventArgs e)
        {
            double Cutting = 0.00;
            for (int i = 0; i < GridBomMaterial.Rows.Count - 1; i++)
            {
                Cutting = Cutting +Convert.ToDouble(GridBomMaterial.Rows[i].Cells[6].Value);
               
            }
            TxtCut.Text = Cutting.ToString();
        }

        private void GridBomMaterial_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            double Cutting = 0.00;
            for (int i = 0; i < GridBomMaterial.Rows.Count - 1; i++)
            {
                Cutting = Cutting + Convert.ToDouble(GridBomMaterial.Rows[i].Cells[6].Value);

            }
            TxtCut.Text = Cutting.ToString();
            for (int i = 0; i < GridBomMaterial.Rows.Count - 1; i++)
            {
                if (Convert.ToDouble(GridBomMaterial.Rows[i].Cells[5].Value) > Convert.ToDouble(GridBomMaterial.Rows[i].Cells[3].Value))
                {
                    MessageBox.Show("From Stock Greater than NeedQty");
                    GridBomMaterial.Rows[i].Cells[5].Value = 0.00;
                    return;

                }


                if (Convert.ToDouble(GridBomMaterial.Rows[i].Cells[5].Value) > Convert.ToDouble(GridBomMaterial.Rows[i].Cells[4].Value))
                {
                    MessageBox.Show("From Stock Greater than Stock Qty");
                    GridBomMaterial.Rows[i].Cells[5].Value = 0.00;
                    return;
                }

            }
        }

        private void GridBomMaterial_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            for (int i = 0; i < GridBomMaterial.Rows.Count - 1; i++)
            {
                if (Convert.ToDouble(GridBomMaterial.Rows[i].Cells[5].Value) > Convert.ToDouble(GridBomMaterial.Rows[i].Cells[3].Value))
                {
                    MessageBox.Show("From Stock Greater than NeedQty");
                    GridBomMaterial.Rows[i].Cells[5].Value = 0.00;
                    return;
                }

                if (Convert.ToDouble(GridBomMaterial.Rows[i].Cells[5].Value) > Convert.ToDouble(GridBomMaterial.Rows[i].Cells[4].Value))
                {
                    MessageBox.Show("From Stock Greater than Stock Qty");
                    GridBomMaterial.Rows[i].Cells[5].Value = 0.00;
                    return;
                }
            }
            double Cutting = 0.00;
            for (int i = 0; i < GridBomMaterial.Rows.Count - 1; i++)
            {
                Cutting = Cutting + Convert.ToDouble(GridBomMaterial.Rows[i].Cells[6].Value);

            }
            TxtCut.Text = Cutting.ToString();
        }

        private void TxtCut_TextChanged(object sender, EventArgs e)
        {
            
        }

        private void TabcuttingPlan_SelectedIndexChanged(object sender, EventArgs e)
        {
            
        }

        private void TxtSProdReqNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("ProdReqNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdRequest");
                FrmV.Show(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtSProdReqNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("ProdReqNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdRequest");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void TxtSProdReqNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("ProdReqNo");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdRequest");
            FrmV.Show(this);
        }

        private void TxtSProdReqNo_TextChanged(object sender, EventArgs e)
        {
            //GrdFillGrid.Rows.Clear();
            DataSet DS = new DataSet();
            DS = BL.SelectProdRequestDS("TextChanged", TxtSProdReqNo.Text, "","","");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                GrdFillGrid.AutoGenerateColumns = false;
                GrdFillGrid.DataSource = DS.Tables[0];
                SW.SWRowHeaderNo(GrdFillGrid);
                //for (int i = 0; i < row; i++)
                //{
                //    GrdFillGrid.Rows.Add();
                //    GrdFillGrid.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["ProdRequestNo"].ToString();
                //    GrdFillGrid.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["ProdRequestDate"]).ToString("dd/MM/yyyy");
                //    GrdFillGrid.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["ItemType"].ToString();
                //    GrdFillGrid.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["ProdSchNo"].ToString();
                //    GrdFillGrid.Rows[i].Cells[4].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["ProdSchDate"]).ToString("dd/MM/yyyy");
                //}
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            FillGrid1();
        }
        private bool ChkInnerGridQty(DataTable DataTab)
        {
           
            bool StrFlag = true;
            for (int i = 0; i < GridSheet.Rows.Count - 1; i++)
            {               
                var data = from row in DtData5.AsEnumerable()
                           where (row.Field<string>("ItemCode").ToString() == Convert.ToString(GridSheet.Rows[i].Cells[0].Value))
                           select row;
                if (!data.Any())
                {
                    MessageBox.Show("Inner Grid In Cutting plan Should not empty: RowNo:"+(i+1)+" ");
                    StrFlag = false;
                    goto End;
                }
            }
        End:      
            return StrFlag;
        }

        private void GridSheet_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            Double qty = 0,weight = 0,a=0;

            if (GridSheet.CurrentCell.ColumnIndex == 3 || GridSheet.CurrentCell.ColumnIndex == 4)
            {
                DataTable DtStk = new DataTable();

                for (int i = 0; i < GridSheet.Rows.Count - 1; i++)
                {
                    String S = "";
                    DtStk = BL.SelectProdRequest("WarehouseStock", txtSCCode.Text, Convert.ToString(GridSheet.Rows[i].Cells[0].Value), "", TxtLocationCode.Text);
                    if (DtStk.Rows.Count > 0)
                    {
                        S = DtStk.Rows[0]["Qty"].ToString();
                    }
                    else
                    {
                        S = "0.00";
                    }
               

                    if (string.IsNullOrEmpty(S))
                    {
                       S="0.0";
                    }

                    if (Convert.ToDouble(GridSheet.Rows[i].Cells[3].Value) > Convert.ToDouble(S))
                    {
                        MessageBox.Show("Qty Greater than Stock Qty");
                        GridSheet.Rows[i].Cells[3].Value = 0.00;
                        return;

                    }


                }
               String Partcode = (Convert.ToString(GridSheet.CurrentRow.Cells[0].Value));
                 qty = (Convert.ToDouble(GridSheet.CurrentRow.Cells[3].Value));
                 if (Partcode != "")
                 {
                     weight = Convert.ToDouble(SW.SWGet_Name("WeightQty", "Tbl_ItemHd", "ItemCode", Partcode));
                 }
                 else
                 {
                     weight = 1;
                 }
                 //weight = (Convert.ToDouble(GridSheet.CurrentRow.Cells[9].Value));
                 if (Convert.ToDouble(GridSheet.CurrentRow.Cells[3].Value) > 0)
                 {
                     a = qty * weight;
                     GridSheet.CurrentRow.Cells[9].Value = a;
                 }



            }
        }

        private void GridSheet_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            Double qty = 0, weight = 0, a = 0;

            if (GridSheet.CurrentCell.ColumnIndex == 3 || GridSheet.CurrentCell.ColumnIndex == 4)
            {
                DataTable DtStk = new DataTable();

                for (int i = 0; i < GridSheet.Rows.Count - 1; i++)
                {
                    String S = "";
                    DtStk = BL.SelectProdRequest("WarehouseStock", txtSCCode.Text, Convert.ToString(GridSheet.Rows[i].Cells[0].Value), "", TxtLocationCode.Text);
                    if (DtStk.Rows.Count > 0)
                    {
                        S = DtStk.Rows[0]["Qty"].ToString();
                    }
                    else
                    {
                        S = "0.00";
                    }

                    if (string.IsNullOrEmpty(S))
                    {
                        S = "0.0";
                    }

                    if (Convert.ToDouble(GridSheet.Rows[i].Cells[3].Value) > Convert.ToDouble(S))
                    {
                        MessageBox.Show("Qty Greater than Stock Qty");
                        GridSheet.Rows[i].Cells[3].Value = 0.00;
                        return;

                    }

                }
                qty = (Convert.ToDouble(GridSheet.CurrentRow.Cells[3].Value));
                if (GridSheet.CurrentRow.Cells[0].Value.ToString() != "")
                {
                    weight = Convert.ToDouble(SW.SWGet_Name("WeightQty", "Tbl_ItemHd", "ItemCode", GridSheet.CurrentRow.Cells[0].Value.ToString()));
                }
                else
                {
                    weight = 1;
                }
                
                //weight = (Convert.ToDouble(GridSheet.CurrentRow.Cells[7].Value));
                if (Convert.ToDouble(GridSheet.CurrentRow.Cells[3].Value) > 0)
                {
                    a = qty * weight;
                    GridSheet.CurrentRow.Cells[9].Value = a;
                }

            }
        }

        private void GrdFillGrid_Sorted(object sender, EventArgs e)
        {
            SW.SWRowHeaderNo(GrdFillGrid);
        }

        private void GrdIssueItem_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void GrdIssueItem_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            double qty = 0;
            double weight = 0;
            double a = 0;
            qty = (Convert.ToDouble(GrdIssueItem.CurrentRow.Cells[3].Value));
            if (GrdIssueItem.CurrentRow.Cells[0].Value.ToString() != "")
            {
                weight = Convert.ToDouble(SW.SWGet_Name("WeightQty", "Tbl_ItemHd", "ItemCode", GrdIssueItem.CurrentRow.Cells[0].Value.ToString()));
            }
            else
            {
                weight = 1;
            }
            if (weight > 0)
            {
                //weight = (Convert.ToDouble(GridSheet.CurrentRow.Cells[7].Value));
                if (Convert.ToDouble(GrdIssueItem.CurrentRow.Cells[3].Value) > 0)
                {
                    a = qty * weight;
                    GrdIssueItem.CurrentRow.Cells[7].Value = a;
                }
            }

            WeightTotal();
        }

        private void TxtJobcardNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbItemType.Text != "")
                {
                    Callsearch("JobcardNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdRequest");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobcardNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbItemType.Text != "")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("JobcardNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdRequest");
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

        private void TxtJobcardNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbItemType.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("JobcardNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdRequest");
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

        private void txtPrdReqQty_Leave(object sender, EventArgs e)
        {
            if (Convert.ToDouble(txtPrdReqQty.Text) > 0)
            {
                if (Convert.ToDouble(txtPrdReqQty.Text) > Convert.ToDouble(TxtSchQty.Text))
                {
                    MessageBox.Show("Production Quantity Should not Greater then JobCard Quantity", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    txtPrdReqQty.Text = "0";
                }
            }
        }

        private void GridReturnItem_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            if (GridReturnItem.ColumnCount == 4)
            {
                Double Returnqty = 0.00;
                Returnqty = Convert.ToDouble(GridReturnItem.CurrentRow.Cells["Retutnqty"].Value);
                if (Returnqty > 0 && txtPrdReqQty.Text!="")
                {
                    if (Returnqty > Convert.ToDouble(txtPrdReqQty.Text))
                    {
                        MessageBox.Show("Return Quantity Should not Greater then Production Quantity", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                        GridReturnItem.CurrentRow.Cells[3].Value = "0";
                    }
                }
            }
        }

        private void Edit_Click(object sender, EventArgs e)
        {

        }

        private void TxtSItemCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("ProdItemEdit");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdRequest");
            FrmV.Show(this);
        }

        private void TxtSItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("ProdItemEdit");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdRequest");
                FrmV.Show(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtSItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("ProdItemEdit");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdRequest");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void TxtSSubCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("ProdSCEdit");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdRequest");
            FrmV.Show(this);
        }

        private void TxtSSubCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("ProdSCEdit");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdRequest");
                FrmV.Show(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtSSubCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("ProdSCEdit");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdRequest");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {

        }

        private void ChkAssembly_CheckedChanged(object sender, EventArgs e)
        {
            //if(ChkAssembly.Checked==true)
            //{
            //    txtPrdSchNo.Clear();
            //    txtPrdSchDate.Clear();
            //}
        }

        private void CmbItemType_SelectedIndexChanged(object sender, EventArgs e)
        {

        }



        private void txtPrdSchNo_TextChanged(object sender, EventArgs e)
        {

        }

        private void textBox1_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("DCNO");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdRequest");
            FrmV.Show(this);
            
        }

        private void TxtPoNo_TextChanged(object sender, EventArgs e)
        {

        }

        //internal void ShowRecords(FrmViewNew frmViewNew)
        //{
        //    throw new NotImplementedException();
        //}

        //internal void ShowRecords(FrmViewNew frmViewNew)
        //{
        //    //throw new NotImplementedException();
        //}
    }
}